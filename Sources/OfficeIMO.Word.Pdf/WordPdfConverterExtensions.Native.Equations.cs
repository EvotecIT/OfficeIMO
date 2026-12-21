using System.Threading;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Pdf;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    // Equations are set by the shared math engine and drawn in the line as vector content.
    public static partial class WordPdfConverterExtensions {
        private const int NativeMathFontByteLimit = 32 * 1024 * 1024;
        // Shorter equations stay in one piece: Word has nothing to gain from breaking them, and one drawing reads as one formula.
        private const double NativeInlineEquationBreakWidth = 36D, NativeDisplayEquationBreakWidth = 120D;

        // Loads the document's math font once per export and lets PDF drawings embed the face that measured the layout.
        private static void PrepareNativeMathFont(WordDocument document, PdfCore.PdfCreateOptions pdfOptions, NativeFontMap nativeFontMap,
            CancellationToken cancellationToken) {
            if (!pdfOptions.ResourcePolicy.AllowSystemFontEmbedding) return;
            if (!EnumerateNativeRevisionRoots(document).Any(root => root.HasDescendant(WordXml.M, "oMath"))) return;

            string? authored = document.SettingsNode().Child(WordXml.M, "mathPr").Child(WordXml.M, "mathFont").Attribute(WordXml.M, "val");
            foreach (string family in new[] { authored, "Cambria Math", "math" }.OfType<string>()
                         .Where(name => name.Trim().Length > 0).Distinct(StringComparer.OrdinalIgnoreCase)) {
                var fonts = new OfficeFontFaceCollection();
                if (!fonts.TryAddInstalledFamily(family, OfficeFontFaceDescriptor.Regular, NativeMathFontByteLimit, cancellationToken, out _, out _,
                        NativeMathFontByteLimit) && !TryAddNativeOfficeMathFont(fonts, family)) continue;
                // A family without a MATH table, such as a text font set as the math font, cannot size roots, fences or scripts.
                if (!fonts.TryResolveFaceForText("x", family, out OfficeFontFace? face, OfficeFontFaceDescriptor.Regular, 11D) ||
                    (face!.Program as IOfficeMathFontProgram)?.MathConstants == null) continue;
                try {
                    pdfOptions.RenderingProfile(new OfficeRenderingProfile("officeimo-word-math", fonts), OfficeRenderingProfileApplyMode.Overlay);
                } catch (Exception exception) when (exception is ArgumentException or InvalidOperationException or NotSupportedException) {
                    continue;
                }
                nativeFontMap.MathFonts = fonts;
                nativeFontMap.MathFontFamily = family;
                return;
            }
        }

        // Office for Mac keeps Cambria Math inside the Cambria collection in its own folder, where a family search by file name misses it.
        private static bool TryAddNativeOfficeMathFont(OfficeFontFaceCollection fonts, string family) {
            if (!string.Equals(family, "Cambria Math", StringComparison.OrdinalIgnoreCase)) return false;
            foreach (string directory in OfficeInstalledApplicationFonts.GetDirectories()) {
                string path = Path.Combine(directory, "Cambria.ttc");
                if (!File.Exists(path) || OfficeTrueTypeFont.LoadOrNull(path, faceName: family) is not { } font || !font.MatchesFamilyName(family)) continue;
                fonts.Add(family, font.CopyStandaloneData(NativeMathFontByteLimit));
                return true;
            }
            return false;
        }

        /// <summary>
        /// Sets an equation as inline drawings, one for each part Word may wrap; <see langword="null"/> stands for a line break.
        /// Returns <see langword="false"/> when the equation has to stay text.
        /// </summary>
        private static bool TryCreateNativeEquationRuns(WordEquationContentSegment segment, WordParagraph sourceRun, WordParagraph paragraph,
            NativeTableRunStyleDefaults tableRunStyle, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap,
            CancellationToken cancellationToken, out List<PdfCore.PdfTextRun?> runs) {
            runs = new List<PdfCore.PdfTextRun?>();
            if (segment.Equation is not { } equation || nativeFontMap?.MathFonts is not { } fonts || segment.EquationElement.IsNone) return false;
            // A link needs text to click, and shown revisions need text to strike or underline.
            if (sourceRun.IsHyperlink || ShowsNativeRevisionMarkup && HasNativeEquationRevision(segment.EquationElement)) return false;
            string text = equation.Text;
            if (string.IsNullOrWhiteSpace(text)) return false;
            IReadOnlyList<WordEquationLayoutPiece> pieces = equation.ToLayoutPieces();
            if (pieces.Count == 0) return false;

            NativeResolvedTextStyle style = ResolveNativeEquationStyle(segment.EquationElement, sourceRun, paragraph, tableRunStyle, nativeDefaults, nativeFontMap);
            double fontSize = style.EffectiveFontSize > 0D ? style.EffectiveFontSize : style.FontSize ?? nativeDefaults.FontSize;
            var renderOptions = new OfficeMathRenderOptions {
                Font = new OfficeFontInfo(nativeFontMap.MathFontFamily, fontSize),
                Color = style.Color ?? OfficeColor.Black,
                Padding = 0D,
                RuleGap = Math.Max(0.75D, fontSize / 16D),
                RuleThickness = Math.Max(0.5D, fontSize / 20D),
                MatrixGap = fontSize * 0.5D,
                DisplayStyle = equation.IsDisplay,
                Fonts = fonts
            };
            var source = new PdfCore.PdfInlineEquation(text);
            bool readable = string.Equals(string.Concat(pieces.Select(piece => piece.Text)), text, StringComparison.Ordinal);
            double breakWidth = equation.IsDisplay ? NativeDisplayEquationBreakWidth : NativeInlineEquationBreakWidth;
            for (int start = 0; start < pieces.Count;) {
                int end = start + 1;
                while (end < pieces.Count && !pieces[end].StartsLine) end++;
                List<WordEquationLayoutPiece> line = pieces.Skip(start).Take(end - start).ToList();
                if (line.Count > 1) {
                    var whole = new WordEquationLayoutPiece(global::OfficeIMO.Drawing.OfficeMath.Row(line.Select(piece => piece.Expression).ToArray()),
                        string.Concat(line.Select(piece => piece.Text)), line[0].StartsLine);
                    if (OfficeMathRenderer.Measure(whole.Expression, renderOptions, cancellationToken).Width <= breakWidth) line = new List<WordEquationLayoutPiece> { whole };
                }
                if (start > 0) runs.Add(null);
                foreach (WordEquationLayoutPiece piece in line) {
                    // Text that does not split along the layout stays whole on the first piece.
                    string? pieceText = readable ? piece.Text : runs.Count == 0 ? text : null;
                    if (!TryCreateNativeEquationRun(piece.Expression, renderOptions, pieceText, source, cancellationToken, out PdfCore.PdfTextRun? run)) return false;
                    if (run == null) continue;
                    runs.Add(run);
                    // The line an equation stands on is at least as tall as the paragraph's own text, whichever part wraps there.
                    runs.Add(CreateNativeParagraphMarkStrut(paragraph, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap));
                }
                start = end;
            }
            if (!runs.Any(run => run != null)) return false;
            nativeFontMap.DrawnEquations.Add(segment.EquationElement);
            return true;
        }

        private static bool TryCreateNativeEquationRun(OfficeMathExpression expression, OfficeMathRenderOptions renderOptions, string? text, PdfCore.PdfInlineEquation source,
            CancellationToken cancellationToken, out PdfCore.PdfTextRun? run) {
            run = null;
            OfficeMathLayoutMetrics metrics = OfficeMathRenderer.Measure(expression, renderOptions, cancellationToken);
            if (!(metrics.Width > 0D) || !(metrics.Height > 0D)) return true;
            // The font's math leading is the white space above a formula that is taller than its line of text.
            double fontSize = renderOptions.Font.Size, leading = 0D;
            if (metrics.Baseline > fontSize * 0.95D &&
                renderOptions.Fonts.TryResolveFaceForText("x", renderOptions.Font.FamilyName, out OfficeFontFace? leadingFace, OfficeFontFaceDescriptor.Regular, fontSize) &&
                leadingFace!.Program is IOfficeMathFontProgram { MathConstants: { } constants })
                leading = Math.Max(0D, constants.GetValue(OfficeMathConstant.MathLeading)) * fontSize / constants.UnitsPerEm;
            var drawing = new OfficeDrawing(Math.Max(1D, metrics.Width), Math.Max(1D, metrics.Height + leading));
            OfficeMathRenderer.AddToDrawing(drawing, expression, 0D, leading, renderOptions, cancellationToken);
            foreach (OfficeDrawingText token in drawing.Elements.OfType<OfficeDrawingText>()) {
                if (string.IsNullOrWhiteSpace(token.RasterText)) continue;
                if (!renderOptions.Fonts.TryResolveFaceForText(token.RasterText, renderOptions.Font.FamilyName, out OfficeFontFace? face,
                        OfficeFontFaceDescriptor.Regular, renderOptions.Font.Size) ||
                    !string.Equals(face!.FamilyName, renderOptions.Font.FamilyName, StringComparison.OrdinalIgnoreCase)) return false;
            }
            OfficeMathRenderer.UsePaintedGlyphs(drawing);
            string? readable = string.IsNullOrWhiteSpace(text) ? null : text;
            run = PdfCore.PdfTextRun.Inline(new PdfCore.PdfInlineImage(drawing, OfficeLength.Points(drawing.Width), OfficeLength.Points(drawing.Height),
                readable, OfficeLength.Points(Math.Min(0D, metrics.Baseline + leading - drawing.Height))) { EquationText = readable, EquationSource = source });
            return true;
        }

        private static bool HasNativeEquationRevision(OfficeXmlNode equation) {
            for (OfficeXmlNode ancestor = equation.Parent; ancestor.Exists; ancestor = ancestor.Parent) {
                if (ancestor.IsTrackedChangeContainer()) return true;
            }
            return equation.DescendantElements().Any(node => node.IsTrackedChangeContainer() ||
                node.IsW("rPr") && (node.WChild("ins").Exists || node.WChild("del").Exists || node.WChild("moveFrom").Exists || node.WChild("moveTo").Exists));
        }

        // Word sizes and colours an equation by the formatting of its own math runs.
        private static NativeResolvedTextStyle ResolveNativeEquationStyle(OfficeXmlNode equation, WordParagraph sourceRun, WordParagraph paragraph,
            NativeTableRunStyleDefaults tableRunStyle, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            OfficeXmlNode mathRun = equation.DescendantElements().FirstOrDefault(node => node.Is(WordXml.M, "r"));
            WordParagraph source = mathRun.Exists ? paragraph._document.RunView(paragraph.Node(), mathRun) : sourceRun;
            return ResolveNativeTextRunStyle(source, tableRunStyleDefaults: tableRunStyle, nativeDefaults: nativeDefaults, nativeFontMap: nativeFontMap);
        }
    }
}
