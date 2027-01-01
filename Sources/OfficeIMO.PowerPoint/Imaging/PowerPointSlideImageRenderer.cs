using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointSlideImageRenderer {
        private const int D = OfficeXmlNamespaces.DrawingML;
        private const int Pml = OfficeXmlNamespaces.PresentationML;

        // Resolve the theme once per render. Separate renders see later edits.
        [ThreadStatic] private static PowerPointSlide? _renderingSlide;
        [ThreadStatic] private static bool _renderingScopeResolved;
        [ThreadStatic] private static PowerPointThemeScope _renderingScope;

        private static PowerPointThemeScope ThemeScope(PowerPointSlide slide) {
            if (!ReferenceEquals(slide, _renderingSlide)) return PowerPointThemeScope.For(slide.PartRef);
            if (!_renderingScopeResolved) {
                _renderingScope = PowerPointThemeScope.For(slide.PartRef);
                _renderingScopeResolved = true;
            }
            return _renderingScope;
        }

        private static OfficeXmlNode GetSlideColorScheme(PowerPointSlide slide) => ThemeScope(slide).ColorScheme;

        private static OfficeXmlNode GetSlideFormatScheme(PowerPointSlide slide) => ThemeScope(slide).FormatScheme;

        /// <summary>The color map the slide's scheme colors go through, or none without a slide.</summary>
        private static OfficeXmlNode GetSlideColorMap(PowerPointSlide? slide) =>
            slide == null ? default : ThemeScope(slide).ColorMap;

        /// <summary>The color map of the slide a part ref names, or none for no slide.</summary>
        private static OfficeXmlNode GetSlideColorMap(PowerPointPartRef slide) =>
            slide.IsNone ? default : PowerPointThemeScope.For(slide).ColorMap;

        private static double ResolveOutlineWidth(IReadOnlyList<OfficeXmlNode> outlines) {
            foreach (OfficeXmlNode outline in outlines) {
                if (outline.Int32Attribute("w") is int width) return width / 12700D;
            }
            return 0.75D;
        }

        /// <summary>The first child with this name in the outlines a shape looks through, or none.</summary>
        private static OfficeXmlNode OutlineChild(IReadOnlyList<OfficeXmlNode> outlines, string name) {
            foreach (OfficeXmlNode outline in outlines) {
                OfficeXmlNode child = outline.Child(D, name);
                if (!child.IsNone) return child;
            }
            return default;
        }

        /// <summary>Converts DrawingML dash percentages to exact lengths in the authored stroke width.</summary>
        private static void ApplyStrokeDash(OfficeShape target, PowerPointShape source,
            IReadOnlyList<OfficeXmlNode> outlines, List<OfficeDiagnostic> diagnostics) {
            OfficeXmlNode outline = outlines.FirstOrDefault(candidate => !candidate.Child(D, "prstDash").IsNone || !candidate.Child(D, "custDash").IsNone);
            target.StrokeDashStyle = MapDash(outline.Child(D, "prstDash").Attribute("val"));
            OfficeXmlNode custom = outline.Child(D, "custDash");
            if (target.StrokeWidth <= 0D) return;
            if (custom.IsNone) {
                if (PresetDashLengths(outline.Child(D, "prstDash").Attribute("val")) is { } lengths) {
                    // Round and square ends are part of the dash, not added to it.
                    double ends = target.StrokeLineCap is null or OfficeStrokeLineCap.Butt ? 0D : 1D;
                    target.StrokeDashArray(lengths.Select((length, index) => Math.Max(0.001D, length + (index % 2 == 0 ? -ends : ends)) * target.StrokeWidth).ToList());
                }
                return;
            }

            var pattern = new List<double>();
            foreach (OfficeXmlNode stop in custom.Children(D, "ds")) {
                pattern.Add(target.StrokeWidth * (stop.Int32Attribute("d") ?? 0) / 100000D);
                pattern.Add(target.StrokeWidth * (stop.Int32Attribute("sp") ?? 0) / 100000D);
            }
            if (pattern.Any(value => value < 0D) || !pattern.Any(value => value > 0D)) {
                AddUnsupportedShapeDiagnostic(diagnostics, source,
                    "Rendered a PowerPoint custom dash pattern without valid positive lengths as a solid outline.",
                    OfficeConversionLossKind.Approximation);
                return;
            }
            target.StrokeDashArray(pattern);
        }

        /// <summary>Dashes and gaps in line widths, or null for a solid line.</summary>
        private static double[]? PresetDashLengths(string? dash) => dash switch {
            "dot" => new[] { 1D, 3D },
            "sysDot" => new[] { 1D, 1D },
            "dash" => new[] { 4D, 3D },
            "sysDash" => new[] { 3D, 1D },
            "lgDash" => new[] { 8D, 3D },
            "dashDot" => new[] { 4D, 3D, 1D, 3D },
            "sysDashDot" => new[] { 3D, 1D, 1D, 1D },
            "lgDashDot" => new[] { 8D, 3D, 1D, 3D },
            "sysDashDotDot" => new[] { 3D, 1D, 1D, 1D, 1D, 1D },
            "lgDashDotDot" => new[] { 8D, 3D, 1D, 3D, 1D, 3D },
            _ => null
        };

        private static void ApplyStrokeLineCapAndJoin(OfficeShape target, IReadOnlyList<OfficeXmlNode> outlines) {
            foreach (OfficeXmlNode outline in outlines) {
                target.StrokeLineCap ??= MapLineCap(outline.Attribute("cap"));
                target.StrokeLineJoin ??= MapLineJoin(outline);
            }
            // A line that states no ends has flat ones in PowerPoint.
            target.StrokeLineCap ??= OfficeStrokeLineCap.Butt;
            target.StrokeLineJoin ??= OfficeStrokeLineJoin.Round;
        }

        // DrawingML ST_LineCap tokens.
        private static OfficeStrokeLineCap? MapLineCap(string? cap) => cap switch {
            "rnd" => OfficeStrokeLineCap.Round,
            "sq" => OfficeStrokeLineCap.Square,
            "flat" => OfficeStrokeLineCap.Butt,
            _ => null
        };

        private static OfficeStrokeLineJoin? MapLineJoin(OfficeXmlNode outline) {
            if (!outline.Child(D, "round").IsNone) {
                return OfficeStrokeLineJoin.Round;
            }

            if (!outline.Child(D, "bevel").IsNone) {
                return OfficeStrokeLineJoin.Bevel;
            }

            if (!outline.Child(D, "miter").IsNone) {
                return OfficeStrokeLineJoin.Miter;
            }

            return null;
        }

        private static void ApplyLineMarkers(OfficeShape target, IReadOnlyList<OfficeXmlNode> outlines) {
            // A closed outline has no ends.
            if (target.Kind != OfficeShapeKind.Line
                && (target.Kind != OfficeShapeKind.Path || target.PathCommands.Any(command => command.Kind == OfficePathCommandKind.Close))) return;

            OfficeXmlNode headEnd = OutlineChild(outlines, "headEnd");
            OfficeXmlNode tailEnd = OutlineChild(outlines, "tailEnd");
            target.StrokeStartMarker = MapLineMarker(headEnd.Attribute("type"), headEnd.Attribute("w"), headEnd.Attribute("len"), target.StrokeWidth);
            target.StrokeEndMarker = MapLineMarker(tailEnd.Attribute("type"), tailEnd.Attribute("w"), tailEnd.Attribute("len"), target.StrokeWidth);
        }

        private static OfficeLineMarker? MapLineMarker(string? type, string? width, string? length, double strokeWidth) =>
            OfficeLineMarker.CreateOfficeLineEnd(MapLineMarkerKind(type), MapLineEndSize(width), MapLineEndSize(length), strokeWidth);

        // DrawingML ST_LineEndType, ST_LineEndWidth and ST_LineEndLength tokens.
        private static OfficeLineMarkerKind MapLineMarkerKind(string? type) => type switch {
            "triangle" => OfficeLineMarkerKind.Triangle,
            "stealth" => OfficeLineMarkerKind.Stealth,
            "diamond" => OfficeLineMarkerKind.Diamond,
            "oval" => OfficeLineMarkerKind.Oval,
            "arrow" => OfficeLineMarkerKind.Arrow,
            _ => OfficeLineMarkerKind.None
        };

        private static int MapLineEndSize(string? size) => size switch { "sm" => 0, "lg" => 2, _ => 1 };

        private static bool ShouldRenderRichText(IReadOnlyList<OfficeRichTextRun> richRuns) =>
            richRuns.Count > 1 ||
            (richRuns.Count == 1 && (richRuns[0].Underline || richRuns[0].Strikethrough ||
                richRuns[0].LinkDestinationName != null || richRuns[0].LinkUri != null ||
                richRuns[0].BackgroundColor.HasValue || richRuns[0].Baseline != OfficeTextBaseline.Normal));

        private static OfficeTextParagraphIndent CreateParagraphIndent(PowerPointEffectiveParagraphStyle style, PowerPointShapeBoundsMapping mapping) {
            double leftMargin = Math.Max(0D, mapping.MapHorizontalLength(style.LeftMarginPoints));
            double firstLine = Math.Max(0D, leftMargin + mapping.MapHorizontalLength(style.FirstLineIndentPoints));
            return firstLine > 0D || leftMargin > 0D
                ? new OfficeTextParagraphIndent(firstLine, leftMargin)
                : OfficeTextParagraphIndent.Empty;
        }

        private static OfficeRichTextRun CreateRichTextRun(string text, PowerPointTextRun? run, PowerPointTextBox textBox, PowerPointParagraph? paragraph, OfficeXmlNode colorScheme, PowerPointShapeBoundsMapping mapping, bool markerRun = false, string? defaultFontFamily = null) {
            OfficeColor color = ResolveTextRunColor(run, textBox, colorScheme, paragraph);
            if (markerRun && paragraph != null)
                color = PowerPointEffectiveRunStyleResolver.ResolveBulletColorForExport(paragraph, textBox, color);
            OfficeColor? backgroundColor = ResolveTextRunBackgroundColor(run, textBox, colorScheme, paragraph);
            return new OfficeRichTextRun(
                ResolvePowerPointDisplayText(text, run, paragraph, markerRun),
                OfficeLength.Points(mapping.MapFontSize(markerRun ? paragraph?.BulletSize?.ToPoints() ?? run?.FontSize?.ToPoints() ?? textBox.FontSize?.ToPoints() ?? 18 : run?.FontSize?.ToPoints() ?? textBox.FontSize?.ToPoints() ?? 18)),
                color,
                run?.Bold == true,
                run?.Italic == true,
                run?.Underline == true,
                ResolveThemeFontReference(
                    (markerRun ? paragraph?.BulletFontFamily : null) ?? run?.FontFamily ?? textBox.FontFamily,
                    run, paragraph, textBox)
                    ?? ResolveTextBoxFallbackFont(textBox, defaultFontFamily),
                run?.Strikethrough == true,
                backgroundColor,
                MapUnderlineStyle(run?.UnderlineStyle),
                MapStrikeStyle(run?.StrikethroughStyle),
                MapBaseline(ResolvePowerPointBaselinePercent(run, paragraph)));
        }

        private static string ResolvePowerPointDisplayText(string text, PowerPointTextRun? run, PowerPointParagraph? paragraph, bool markerRun = false) {
            // An equation has no run, and capitals would rename its variables.
            if (run == null) return text;
            OfficeCapitalization? capitalization = ResolvePowerPointCapitalization(run, paragraph);
            if (markerRun || capitalization is not (OfficeCapitalization.AllCaps or OfficeCapitalization.SmallCaps)) {
                return text;
            }

            return OfficeTextCaseTransformer.Apply(text, OfficeTextCase.Uppercase,
                ResolvePowerPointRunCulture(ResolvePowerPointLanguage(run, paragraph)));
        }

        private static string ResolvePowerPointDisplayText(PowerPointTextBox textBox) {
            if (!textBox.Paragraphs.Any(paragraph => paragraph.ShownInlineNodes.Any(node => node.IsEquation || node.Run != null &&
                    ResolvePowerPointCapitalization(node.Run, paragraph) is OfficeCapitalization.AllCaps or OfficeCapitalization.SmallCaps))) {
                return textBox.Text;
            }

            return string.Join(Environment.NewLine, textBox.Paragraphs.Select(paragraph =>
                string.Concat(paragraph.ShownInlineNodes.Select(node =>
                    node.Run == null ? node.Text : ResolvePowerPointDisplayText(node.Text, node.Run, paragraph)))));
        }

        private static OfficeCapitalization? ResolvePowerPointCapitalization(PowerPointTextRun? run, PowerPointParagraph? paragraph) {
            if (run?.Capitalization.HasValue == true) return run.Capitalization;
            if (paragraph == null) return null;
            // DrawingML ST_TextCapsType tokens.
            return ParagraphDefaultRunProperties(paragraph).Attribute("cap") switch {
                "none" => OfficeCapitalization.None,
                "small" => OfficeCapitalization.SmallCaps,
                "all" => OfficeCapitalization.AllCaps,
                _ => null
            };
        }

        /// <summary>The paragraph's <c>a:pPr/a:defRPr</c>, or none.</summary>
        private static OfficeXmlNode ParagraphDefaultRunProperties(PowerPointParagraph paragraph) =>
            paragraph.PropertiesElement.Child(D, "defRPr");

        private static string? ResolvePowerPointLanguage(PowerPointTextRun? run, PowerPointParagraph? paragraph) =>
            !string.IsNullOrWhiteSpace(run?.Language)
                ? run!.Language
                : paragraph == null ? null : ParagraphDefaultRunProperties(paragraph).Attribute("lang");

        private static double? ResolvePowerPointBaselinePercent(PowerPointTextRun? run, PowerPointParagraph? paragraph) {
            if (run?.BaselinePercent.HasValue == true) return run.BaselinePercent;
            int? inherited = paragraph == null ? null : ParagraphDefaultRunProperties(paragraph).Int32Attribute("baseline");
            return inherited.HasValue ? inherited.Value / 1000D : (double?)null;
        }

        private static CultureInfo ResolvePowerPointRunCulture(string? language) {
            if (!string.IsNullOrWhiteSpace(language)) {
                try {
                    return CultureInfo.GetCultureInfo(language!);
                } catch (CultureNotFoundException) {
                    // Invalid or unsupported tags fall back deterministically for image export.
                }
            }

            return CultureInfo.InvariantCulture;
        }

        private static void AddSmallCapsApproximationDiagnosticIfNeeded(
            PowerPointTextBox textBox,
            List<OfficeDiagnostic> diagnostics) {
            if (!textBox.Paragraphs.Any(paragraph => paragraph.ShownInlineNodes.Any(node => node.Run != null &&
                    ResolvePowerPointCapitalization(node.Run, paragraph) == OfficeCapitalization.SmallCaps && !string.IsNullOrEmpty(node.Text)))) {
                return;
            }

            diagnostics.Add(OfficeImageExportDiagnostics.Create(
                OfficeDiagnosticSeverity.Warning,
                PowerPointImageExportDiagnosticCodes.SmallCapsApproximated,
                "Rendered native PowerPoint small caps as uppercase glyphs; reduced small-cap glyph sizing is approximated.",
                DescribeShape(textBox),
                OfficeConversionLossKind.Approximation));
        }

        private static void AddBaselineApproximationDiagnosticIfNeeded(
            PowerPointTextBox textBox,
            List<OfficeDiagnostic> diagnostics) {
            if (!textBox.Paragraphs.Any(paragraph => paragraph.ShownInlineNodes.Any(node => node.Run != null &&
                    IsPowerPointBaselineApproximated(ResolvePowerPointBaselinePercent(node.Run, paragraph))))) {
                return;
            }

            diagnostics.Add(OfficeImageExportDiagnostics.Create(
                OfficeDiagnosticSeverity.Warning,
                PowerPointImageExportDiagnosticCodes.BaselinePercentApproximated,
                "Rendered a native PowerPoint baseline percentage using the shared superscript or subscript geometry; the exact authored percentage is not representable.",
                DescribeShape(textBox),
                OfficeConversionLossKind.Approximation));
        }

        private static bool IsPowerPointBaselineApproximated(double? baselinePercent) =>
            baselinePercent.HasValue && baselinePercent.Value != 0D &&
            Math.Abs(baselinePercent.Value - 30D) > 0.0001D &&
            Math.Abs(baselinePercent.Value + 25D) > 0.0001D;

        private static void AddWavyDoubleUnderlineApproximationDiagnosticIfNeeded(
            PowerPointTextBox textBox,
            List<OfficeDiagnostic> diagnostics) {
            if (!textBox.Paragraphs.SelectMany(paragraph => paragraph.ShownInlineNodes)
                .Any(node => node.Run?.UnderlineStyle == OfficeTextDecorationStyle.WavyDouble && !string.IsNullOrEmpty(node.Text))) {
                return;
            }

            diagnostics.Add(OfficeImageExportDiagnostics.Create(
                OfficeDiagnosticSeverity.Warning,
                PowerPointImageExportDiagnosticCodes.WavyDoubleUnderlineApproximated,
                "Rendered native PowerPoint double-wavy underline as a double solid underline because the shared Drawing model cannot represent the compound pattern.",
                DescribeShape(textBox),
                OfficeConversionLossKind.Approximation));
        }

        private static OfficeTextDecorationStyle MapUnderlineStyle(OfficeTextDecorationStyle? style) => style switch {
            null or OfficeTextDecorationStyle.None => OfficeTextDecorationStyle.None,
            OfficeTextDecorationStyle.Double or OfficeTextDecorationStyle.WavyDouble => OfficeTextDecorationStyle.Double,
            OfficeTextDecorationStyle.Dotted or OfficeTextDecorationStyle.DottedHeavy => OfficeTextDecorationStyle.Dotted,
            OfficeTextDecorationStyle.Dashed or OfficeTextDecorationStyle.DashedHeavy or
                OfficeTextDecorationStyle.DashedLong or OfficeTextDecorationStyle.DashedLongHeavy or
                OfficeTextDecorationStyle.DotDash or OfficeTextDecorationStyle.DotDashHeavy or
                OfficeTextDecorationStyle.DotDotDash or OfficeTextDecorationStyle.DotDotDashHeavy => OfficeTextDecorationStyle.Dashed,
            OfficeTextDecorationStyle.Wavy or OfficeTextDecorationStyle.WavyHeavy => OfficeTextDecorationStyle.Wavy,
            _ => OfficeTextDecorationStyle.Single
        };

        private static OfficeTextDecorationStyle MapStrikeStyle(OfficeTextDecorationStyle? style) => style switch {
            OfficeTextDecorationStyle.Double => OfficeTextDecorationStyle.Double,
            OfficeTextDecorationStyle.Single => OfficeTextDecorationStyle.Single,
            _ => OfficeTextDecorationStyle.None
        };

        private static OfficeTextBaseline MapBaseline(double? baselinePercent) => baselinePercent switch {
            > 0D => OfficeTextBaseline.Superscript,
            < 0D => OfficeTextBaseline.Subscript,
            _ => OfficeTextBaseline.Normal
        };

        private static OfficeColor ResolveTextRunColor(PowerPointTextRun? run, PowerPointTextBox textBox, OfficeXmlNode colorScheme,
            PowerPointParagraph? paragraph = null) {
            if (run == null && paragraph == null) return ResolveTextBoxColor(textBox, colorScheme);
            paragraph ??= FindRunParagraph(textBox.Paragraphs, run!);
            return PowerPointEffectiveRunStyleResolver.ResolveShownTextColor(run, paragraph, textBox);
        }

        /// <summary>
        /// The paragraph of <paramref name="paragraphs"/> that holds the run: the parent of an <c>a:r</c>, or of an
        /// <c>a:fld</c> that has run properties; a field without them, or a run that is not attached, has none.
        /// </summary>
        private static PowerPointParagraph? FindRunParagraph(IEnumerable<PowerPointParagraph> paragraphs, PowerPointTextRun run) {
            OfficeXmlNode element = run.Element;
            OfficeXmlNode parent = element.Is(D, "r") || element.Is(D, "fld") && !element.Child(D, "rPr").IsNone
                ? element.Parent
                : default;
            if (parent.IsNone) return null;
            return paragraphs.FirstOrDefault(item => item.Element == parent);
        }

        private static OfficeColor ResolveTextBoxColor(PowerPointTextBox textBox, OfficeXmlNode colorScheme) {
            PowerPointParagraph? paragraph = textBox.Paragraphs.FirstOrDefault(item =>
                item.ShownInlineNodes.Any(node => node.Run != null && !string.IsNullOrEmpty(node.Text)))
                ?? textBox.Paragraphs.FirstOrDefault();
            PowerPointTextRun? run = paragraph?.ShownInlineNodes
                .FirstOrDefault(node => node.Run != null && !string.IsNullOrEmpty(node.Text))?.Run;
            return PowerPointEffectiveRunStyleResolver.ResolveShownTextColor(run, paragraph, textBox);
        }

        private static OfficeColor? ResolveTextRunBackgroundColor(PowerPointTextRun? run, PowerPointTextBox textBox,
            OfficeXmlNode colorScheme, PowerPointParagraph? paragraph = null) {
            if (run != null) paragraph ??= FindRunParagraph(textBox.Paragraphs, run);
            return ResolveTextBoxHighlightColor(run, paragraph, textBox);
        }

        private static OfficeAlignment MapTextAlignment(OfficeAlignment? alignment) => alignment switch {
            OfficeAlignment.Center => OfficeAlignment.Center,
            OfficeAlignment.Right or OfficeAlignment.End => OfficeAlignment.Right,
            OfficeAlignment.Justify or OfficeAlignment.Distribute => OfficeAlignment.Justify,
            _ => OfficeAlignment.Left
        };

        // DrawingML ST_PresetLineDashVal tokens.
        private static OfficeStrokeDashStyle MapDash(string? dash) => dash switch {
            "lgDashDotDot" or "sysDashDotDot" => OfficeStrokeDashStyle.DashDotDot,
            "dashDot" or "lgDashDot" or "sysDashDot" => OfficeStrokeDashStyle.DashDot,
            "dot" or "sysDot" => OfficeStrokeDashStyle.Dot,
            "dash" or "lgDash" or "sysDash" => OfficeStrokeDashStyle.Dash,
            _ => OfficeStrokeDashStyle.Solid
        };

        private static bool TryParseOfficeColor(string? value, out OfficeColor color) {
            color = default;
            if (string.IsNullOrWhiteSpace(value)) {
                return false;
            }

            string normalized = value!.Trim();
            if (normalized.StartsWith("#", StringComparison.Ordinal)) {
                normalized = normalized.Substring(1);
            }

            return OfficeColor.TryParse(normalized, OfficeColorSyntax.Hex, out color);
        }

        private static string DescribeShape(PowerPointShape shape) =>
            string.IsNullOrWhiteSpace(shape.Name) ? "PowerPoint shape" : "PowerPoint shape '" + shape.Name + "'";

        private static void AddUnsupportedShapeDiagnostic(
            List<OfficeDiagnostic> diagnostics,
            PowerPointShape shape,
            string message,
            OfficeConversionLossKind lossKind = OfficeConversionLossKind.Omission, string? diagnosticCode = null) {
            // A look that is left out everywhere is told once for the slide. Content that is missing is named shape by shape.
            if (lossKind == OfficeConversionLossKind.Approximation && diagnostics.Exists(item => item.Message == message)) return;
            diagnostics.Add(OfficeImageExportDiagnostics.Create(
                OfficeDiagnosticSeverity.Warning,
                diagnosticCode ?? PowerPointImageExportDiagnosticCodes.UnsupportedShape,
                message,
                DescribeShape(shape),
                lossKind));
        }

        private readonly struct PowerPointShapeBoundsMapping {
            internal static PowerPointShapeBoundsMapping Identity { get; } = new PowerPointShapeBoundsMapping(0D, 0D, 1D, 1D);

            private readonly double _offsetX;
            private readonly double _offsetY;
            private readonly double _scaleX;
            private readonly double _scaleY;
            private readonly bool _hasTransformedAncestor;
            private readonly double _originX, _originY;

            internal PowerPointShapeBoundsMapping(double offsetX, double offsetY,
                double scaleX, double scaleY,
                bool hasTransformedAncestor = false, double originX = 0D, double originY = 0D) {
                _offsetX = offsetX;
                _offsetY = offsetY;
                _scaleX = scaleX;
                _scaleY = scaleY;
                _hasTransformedAncestor = hasTransformedAncestor;
                _originX = originX;
                _originY = originY;
            }

            internal bool HasTransformedAncestor => _hasTransformedAncestor;

            /// <summary>Where the drawing of a group begins on the slide.</summary>
            internal double OriginX => _originX;
            internal double OriginY => _originY;

            internal double MapX(double value) => _offsetX + (value * _scaleX);

            internal double MapY(double value) => _offsetY + (value * _scaleY);

            internal double MapWidth(double value) => value * _scaleX;

            internal double MapHeight(double value) => value * _scaleY;

            internal double MapHorizontalLength(double value) => value * Math.Abs(_scaleX);

            internal double MapVerticalLength(double value) => value * Math.Abs(_scaleY);

            internal double MapFontSize(double value) => value * Math.Abs(_scaleY);

            internal double MapStrokeWidth(double value) => value * Math.Sqrt(Math.Abs(_scaleX * _scaleY));

            internal PowerPointShapeBoundsMapping WithTransformedAncestor(bool value) =>
                new PowerPointShapeBoundsMapping(_offsetX, _offsetY, _scaleX,
                    _scaleY, _hasTransformedAncestor || value, _originX, _originY);

            internal PowerPointShapeBoundsMapping Compose(PowerPointShapeBoundsMapping child) =>
                new PowerPointShapeBoundsMapping(
                    _offsetX + (child._offsetX * _scaleX),
                    _offsetY + (child._offsetY * _scaleY),
                    _scaleX * child._scaleX,
                    _scaleY * child._scaleY,
                    _hasTransformedAncestor || child._hasTransformedAncestor, _originX, _originY);
        }
    }
}
