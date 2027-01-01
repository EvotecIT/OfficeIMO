using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointSlideImageRenderer {
        internal static OfficeDrawing CreateTextBoxDrawing(PowerPointTextBox textBox,
            double width, double height, List<OfficeDiagnostic> diagnostics,
            Func<string?, double, string?, OfficeFontStyle, double> measure, string? defaultFontFamily = null,
            CancellationToken cancellationToken = default, Func<IEnumerable<OfficeRichTextRun>, OfficeDrawing, bool>? applyEffectFonts = null) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!textBox.TryGetExportBoundsPoints(out _, out _, out _, out _))
                throw new ArgumentException("The text box has no renderable bounds.", nameof(textBox));
            OfficeXmlNode colors = textBox.OwnerSlide == null ? default : GetSlideColorScheme(textBox.OwnerSlide);
            PowerPointShapePaintContext context = CreatePaintContext(textBox, 0D, 0D, diagnostics, _ => null, cancellationToken);
            return CreateFittedTextBoxDrawing(textBox, width, height, diagnostics, colors, measure, defaultFontFamily, cancellationToken, context.ScaleX, context.ScaleY, context,
                applyEffectFonts: applyEffectFonts);
        }

        private static string ResolveTextBoxFallbackFont(PowerPointTextBox textBox, string? defaultFontFamily) =>
            defaultFontFamily ?? PowerPointTextDefaults.ResolveBodyLatinFont(textBox.OwnerSlide) ?? "Calibri";

        private static void ReportCharacterSpacing(PowerPointTextBox textBox, List<OfficeDiagnostic> diagnostics,
            CancellationToken cancellationToken) {
            var inheritedSpacingByLevel = new Dictionary<int, int?>();
            if (!textBox.Paragraphs.Any(paragraph => paragraph.ShownInlineNodes.Any(node => {
                cancellationToken.ThrowIfCancellationRequested();
                return node.Run is { } run && !string.IsNullOrEmpty(run.Text)
                    && PowerPointEffectiveRunStyleResolver.ResolveCharacterSpacingPoints(run, paragraph, textBox,
                        inheritedSpacingByLevel).GetValueOrDefault() != 0;
            }))) return;
            diagnostics.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
                "powerpoint-character-spacing-approximated",
                "Shared text rendering uses default character spacing; authored spacing is retained in the presentation.",
                DescribeShape(textBox), OfficeConversionLossKind.Approximation));
        }

        private static void ReportTextWarp(PowerPointTextBox textBox, List<OfficeDiagnostic> diagnostics) {
            string? warp = textBox.XmlElement.Child(Pml, "txBody").Child(D, "bodyPr").Child(D, "prstTxWarp").Attribute("prst");
            if (warp != null && warp != "textNoShape")
                AddUnsupportedShapeDiagnostic(diagnostics, textBox, "Rendered curved or stretched PowerPoint text on straight lines.",
                    OfficeConversionLossKind.Approximation, "powerpoint-text-warp-approximated");
        }

        private static IEnumerable<OfficeRichTextRun> CreateEffectiveTextRuns(string text, PowerPointTextRun? run,
            PowerPointTextBox textBox, PowerPointParagraph paragraph, OfficeXmlNode colors,
            PowerPointShapeBoundsMapping mapping, string? defaultFontFamily = null, CancellationToken cancellationToken = default,
            bool equation = false) {
            cancellationToken.ThrowIfCancellationRequested();
            if (run == null && !equation) {
                yield return CreateRichTextRun(text, run, textBox, paragraph, colors, mapping, defaultFontFamily: defaultFontFamily);
                yield break;
            }
            IReadOnlyList<PowerPointEffectiveTextSegment> parts = run != null ? ResolveTextSegments(run, paragraph, textBox)
                : new[] { new PowerPointEffectiveTextSegment(text, PowerPointEffectiveRunStyleResolver.ResolveEquation(paragraph,
                    PowerPointEffectiveRunStyleResolver.TextBoxListStyle(textBox), PowerPointEffectiveRunStyleResolver.TextBoxMasterStyle(textBox))) };
            TextPaint? paint = CreateTextPaint(run, paragraph, textBox);
            foreach (PowerPointEffectiveTextSegment part in parts) {
                cancellationToken.ThrowIfCancellationRequested();
                PowerPointEffectiveRunStyle style = part.Style;
                string value = style.Capitalization is OfficeCapitalization.AllCaps or OfficeCapitalization.SmallCaps
                    ? OfficeTextCaseTransformer.Apply(part.Text, OfficeTextCase.Uppercase, ResolvePowerPointRunCulture(style.Language)) : part.Text;
                OfficeColor color = PowerPointEffectiveRunStyleResolver.ResolveShownTextColor(run, paragraph, textBox);
                string? link = run?.Hyperlink is { IsAbsoluteUri: true } uri ? uri.AbsoluteUri : null;
                string? destination = PowerPointHyperlinkResolver.TryParseSlideFragment(run?.Hyperlink, out int targetSlide)
                    ? PowerPointHyperlinkResolver.GetSlideDestinationName(targetSlide) : null;
                var underline = MapUnderlineStyle(style.UnderlineStyle?.ToOfficeStyle());
                if (run?.HidesUnderline == true) underline = OfficeTextDecorationStyle.None;
                else if (link != null && underline == OfficeTextDecorationStyle.None) underline = OfficeTextDecorationStyle.Single;
                bool struck = style.StrikeStyle is { } strike && strike != OfficeTextDecorationStyle.None;
                yield return new OfficeRichTextRun(value,
                    OfficeLength.Points(mapping.MapFontSize(style.FontSizePoints ?? PowerPointTextDefaults.DefaultFontSizePoints)),
                    color, style.Bold ?? false, style.Italic ?? false,
                    underline != OfficeTextDecorationStyle.None, style.FontName ?? ResolveTextBoxFallbackFont(textBox, defaultFontFamily),
                    struck,
                    ResolveTextRunBackgroundColor(run, textBox, colors, paragraph), underline, MapStrikeStyle(style.StrikeStyle),
                    MapBaseline(style.BaselinePercent)) { LinkUri = link, LinkDestinationName = destination, Paint = paint, 
                    // The drawing has one color for both lines, so text that is also struck through keeps its own for them.
                    DecorationColor = struck ? null : PowerPointEffectiveRunStyleResolver.ResolveUnderlineColor(run) };
            }
        }
    }
}
