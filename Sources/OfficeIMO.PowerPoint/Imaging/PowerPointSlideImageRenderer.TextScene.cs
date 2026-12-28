using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointSlideImageRenderer {
        internal static OfficeDrawing CreateTextBoxDrawing(PowerPointTextBox textBox,
            double width, double height, List<OfficeDiagnostic> diagnostics,
            Func<string?, double, string?, OfficeFontStyle, double> measure, string? defaultFontFamily = null,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!textBox.TryGetExportBoundsPoints(out _, out _, out _, out _))
                throw new ArgumentException("The text box has no renderable bounds.", nameof(textBox));
            OfficeXmlNode colors = textBox.OwnerSlide == null ? default : GetSlideColorScheme(textBox.OwnerSlide);
            PowerPointShapePaintContext context = CreatePaintContext(textBox, 0D, 0D, diagnostics, _ => null, cancellationToken);
            return CreateFittedTextBoxDrawing(textBox, width, height, diagnostics, colors, measure, defaultFontFamily, cancellationToken, context.ScaleX, context.ScaleY);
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

        private static void ReportTextEffects(PowerPointTextBox textBox, List<OfficeDiagnostic> diagnostics) {
            string? warp = textBox.XmlElement.Child(Pml, "txBody").Child(D, "bodyPr").Child(D, "prstTxWarp").Attribute("prst");
            if (warp != null && warp != "textNoShape")
                diagnostics.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning, "powerpoint-text-warp-approximated",
                    "Rendered curved or stretched PowerPoint text on straight lines.", DescribeShape(textBox), OfficeConversionLossKind.Approximation));
            if (textBox.Paragraphs.Any(paragraph => paragraph.Runs.Any(run => !string.IsNullOrWhiteSpace(run.Text)
                && PowerPointEffectiveRunStyleResolver.HasTextEffectsForExport(run, paragraph, textBox))))
                diagnostics.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning, "powerpoint-text-effects-approximated",
                    "Rendered PowerPoint text in one color, without its outline, gradient, shadow or other effects.", DescribeShape(textBox), OfficeConversionLossKind.Approximation));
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
            // The text box falls back to its first run, which says nothing about an equation beside it.
            PowerPointTextBox? defaults = equation ? null : textBox;
            foreach (PowerPointEffectiveTextSegment part in parts) {
                cancellationToken.ThrowIfCancellationRequested();
                PowerPointEffectiveRunStyle style = part.Style;
                string value = style.Capitalization is OfficeCapitalization.AllCaps or OfficeCapitalization.SmallCaps
                    ? OfficeTextCaseTransformer.Apply(part.Text, OfficeTextCase.Uppercase, ResolvePowerPointRunCulture(style.Language)) : part.Text;
                OfficeColor color = PowerPointEffectiveRunStyleResolver.ResolveTextColorForExport(run, paragraph, textBox)
                    ?? OfficeColor.Black;
                string? link = run?.Hyperlink is { IsAbsoluteUri: true } uri ? uri.AbsoluteUri : null;
                string? destination = PowerPointHyperlinkResolver.TryParseSlideFragment(run?.Hyperlink, out int targetSlide)
                    ? PowerPointHyperlinkResolver.GetSlideDestinationName(targetSlide) : null;
                var underline = MapUnderlineStyle(style.UnderlineStyle?.ToOfficeStyle());
                if (link != null && underline == OfficeTextDecorationStyle.None) underline = OfficeTextDecorationStyle.Single;
                yield return new OfficeRichTextRun(value,
                    OfficeLength.Points(mapping.MapFontSize(style.FontSizePoints ?? defaults?.FontSize?.ToPoints() ?? PowerPointTextDefaults.DefaultFontSizePoints)),
                    color, style.Bold ?? defaults?.Bold ?? false, style.Italic ?? defaults?.Italic ?? false,
                    underline != OfficeTextDecorationStyle.None, style.FontName ?? defaults?.FontFamily ?? ResolveTextBoxFallbackFont(textBox, defaultFontFamily),
                    style.StrikeStyle is { } strike && strike != OfficeTextDecorationStyle.None,
                    ResolveTextRunBackgroundColor(run, textBox, colors, paragraph), underline, MapStrikeStyle(style.StrikeStyle),
                    MapBaseline(style.BaselinePercent)) { LinkUri = link, LinkDestinationName = destination };
            }
        }
    }
}
