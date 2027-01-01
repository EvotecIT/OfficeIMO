using System.Threading;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Pdf;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    // Equations are set by the shared math engine and drawn in the line as vector content.
    public static partial class WordPdfConverterExtensions {
        private const int NativeMathFontByteLimit = 32 * 1024 * 1024;

        // Loads the document's math font once per export and lets PDF drawings embed the face that measured the layout.
        private static void PrepareNativeMathFont(WordDocument document, PdfCore.PdfCreateOptions pdfOptions, NativeFontMap nativeFontMap,
            CancellationToken cancellationToken) {
            nativeFontMap.CancellationToken = cancellationToken;
            if (!pdfOptions.ResourcePolicy.AllowSystemFontEmbedding) return;
            if (!EnumerateNativeRevisionRoots(document).Any(root => root.HasDescendant(WordXml.M, "oMath"))) return;

            string? authored = !pdfOptions.ResourcePolicy.AllowDocumentFontEmbedding ? null : document.SettingsNode().Child(WordXml.M, "mathPr").Child(WordXml.M, "mathFont").Attribute(WordXml.M, "val");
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
                nativeFontMap.MathLineMetrics = OfficeOpenTypeLineMetrics.TryRead(face.Program.GetFontDataForShaping());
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
            out List<PdfCore.PdfTextRun?> runs) {
            runs = new List<PdfCore.PdfTextRun?>();
            if (segment.Equation is not { } equation || nativeFontMap?.MathFonts is not { } fonts || segment.EquationElement.IsNone) return false;
            NativeEquationRevision revision = default;
            // An equation changed only in part stays text.
            if (ShowsNativeRevisionMarkup && !TryGetNativeEquationRevision(segment.EquationElement, out revision)) return false;
            string text = equation.Text;
            if (string.IsNullOrWhiteSpace(text)) return false;
            // Without a color or a style in its runs an equation has one color, and a tracked one has its reviewer's.
            bool colored = !revision.Color.HasValue && segment.EquationElement.DescendantElements().Any(node => node.IsW("color") || node.IsW("rStyle"));
            IReadOnlyList<WordEquationLayoutPiece> pieces = equation.ToLayoutPieces(colored ? ResolveColor : null);
            if (pieces.Count == 0) return false;

            NativeResolvedTextStyle style = ResolveNativeEquationStyle(segment.EquationElement.DescendantElements().FirstOrDefault(node => node.Is(WordXml.M, "r")),
                sourceRun, paragraph, tableRunStyle, nativeDefaults, nativeFontMap);
            double fontSize = style.EffectiveFontSize > 0D ? style.EffectiveFontSize : style.FontSize ?? nativeDefaults.FontSize;
            var renderOptions = new OfficeMathRenderOptions {
                Font = new OfficeFontInfo(nativeFontMap.MathFontFamily, fontSize),
                Color = revision.Color ?? style.Color ?? OfficeColor.Black,
                Padding = 0D,
                RuleGap = Math.Max(0.75D, fontSize / 16D),
                RuleThickness = Math.Max(0.5D, fontSize / 20D),
                MatrixGap = fontSize * 0.5D,
                DisplayStyle = equation.IsDisplay,
                WordLayout = true,
                Fonts = fonts
            };
            var layout = new NativeEquationLayout(renderOptions, nativeFontMap, new PdfCore.PdfInlineEquation(text), revision,
                Math.Max(0D, ResolveNativeEquationLineShare(paragraph, nativeDefaults) - 1D), ResolveNativeEquationLink(sourceRun, nativeDefaults), nativeFontMap.CancellationToken);
            // Text that does not split along the layout stays whole on the first piece.
            bool readable = string.Equals(string.Concat(pieces.Select(piece => piece.Text)), text, StringComparison.Ordinal);
            string? PieceText(IEnumerable<WordEquationLayoutPiece> line, bool first) =>
                readable ? string.Concat(line.Select(piece => piece.Text)) : first ? text : null;

            if (equation.IsDisplay && ResolveNativeDisplayMathAlign(paragraph) is { } align) {
                List<NativeEquationLine> lines = BreakNativeDisplayEquation(pieces, layout, ResolveNativeEquationWidth(paragraph, nativeDefaults, nativeFontMap), equation.WrapIndent);
                if (align != OfficeAlignment.Right && !IsNativeEquationCentredByLine(paragraph)) AlignNativeEquationLines(lines);
                double width = align == OfficeAlignment.Center && !IsNativeEquationCentredByLine(paragraph)
                    ? lines.Max(line => line.Indent + line.Width) : 0D;
                double full = lines.Any(line => line.Indent > 0D) && width == 0D && align != OfficeAlignment.Left
                    ? ResolveNativeEquationWidth(paragraph, nativeDefaults, nativeFontMap) ?? 0D : 0D;
                for (int index = 0; index < lines.Count; index++) {
                    NativeEquationLine line = lines[index];
                    // The break takes no part in the height of the lines around it.
                    if (index > 0) runs.Add(new PdfCore.PdfTextRun("\n", fontSize: OfficeLength.Points(1D)));
                    if (!layout.TryDraw(line.Expression, PieceText(line.Pieces, index == 0), line.Indent,
                            Math.Max(width, line.Indent > 0D ? full : 0D), display: true, out PdfCore.PdfTextRun? run)) return false;
                    if (run != null) runs.Add(run);
                }
            } else if (equation.FillsColumn && ResolveNativeEquationWidth(paragraph, nativeDefaults, nativeFontMap) is { } column) {
                OfficeMathExpression whole = pieces.Count == 1 ? pieces[0].Expression
                    : global::OfficeIMO.Drawing.OfficeMath.Row(pieces.Select(piece => piece.Expression).ToArray());
                double free = Math.Max(0D, column - layout.MeasureWidth(whole));
                if (!layout.TryDraw(whole, text, free / 2D, column, display: true, out PdfCore.PdfTextRun? run)) return false;
                runs.Add(run);
            } else {
                if (ResolveNativeEquationWidth(paragraph, nativeDefaults, nativeFontMap) is { } line) pieces = BreakWidePieces(pieces, layout, line);
                for (int index = 0; index < pieces.Count; index++) {
                    WordEquationLayoutPiece piece = pieces[index];
                    if (index > 0 && piece.StartsLine) runs.Add(null);
                    if (!layout.TryDraw(piece.Expression, PieceText(new[] { piece }, index == 0), 0D, 0D, display: false, out PdfCore.PdfTextRun? run)) return false;
                    if (run == null) continue;
                    runs.Add(run);
                    // The line an equation stands on is at least as tall as the paragraph's own text, whichever part wraps there.
                    runs.Add(CreateNativeParagraphMarkStrut(paragraph, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap));
                }
            }
            if (!runs.Any(run => run != null)) return false;
            if (CurrentNativeReviewMarkup is { } markup && (revision.Color.HasValue || markup.IsInRevision(segment.EquationElement)))
                for (int index = 0; index < runs.Count; index++) runs[index] = runs[index]?.WithLayoutAnchor(markup.GetRevisedLineAnchor(segment.EquationElement));
            // Headers, footers and notes were recorded before the PDF is written; writing them changes nothing here.
            if (!nativeFontMap.DrawnEquations.Contains(segment.EquationElement)) nativeFontMap.DrawnEquations.Add(segment.EquationElement);
            return true;

            // The lines and fences of a structure have the color of its control properties, or that of plain text in the paragraph.
            OfficeColor? ResolveColor(OfficeXmlNode node) {
                if (!node.Is(WordXml.M, "r") && node.Child(WordXml.M, node.LocalName + "Pr").Child(WordXml.M, "ctrlPr") is { Exists: true } control) node = control;
                return ResolveNativeEquationStyle(node, sourceRun, paragraph, tableRunStyle, nativeDefaults, nativeFontMap).Color ?? OfficeColor.Black;
            }
        }

        private static (string? Uri, string? DestinationName, string? Contents) ResolveNativeEquationLink(WordParagraph sourceRun, NativeDocumentDefaults nativeDefaults) {
            if (!sourceRun.IsHyperlink || sourceRun.Hyperlink is not { } hyperlink) return default;
            (string? uri, _, string? destination) = ResolveNativeHyperlinkTarget(hyperlink, nativeDefaults.BookmarkTargets);
            return uri == null && destination == null ? default : (uri, destination, GetNativeHyperlinkContents(hyperlink));
        }

        /// <summary>
        /// Sets the equations of a header, a footer or a note once in advance: such a story is laid out while the PDF is written,
        /// after the equations left as text are reported.
        /// </summary>
        private static void RecordNativeDeferredEquations(WordDocument document, IEnumerable<OfficeXmlNode> paragraphs, WordSection section, WordPdfExportOptions? options,
            NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            if (nativeFontMap.MathFonts == null) return;
            foreach (OfficeXmlNode source in paragraphs) {
                if (!source.HasDescendant(WordXml.M, "oMath")) continue;
                WordParagraph paragraph = document.ParagraphView(source);
                if (WritesNativeEquationsAsText(paragraph, section, options)) continue;
                foreach (WordEquationContentSegment segment in GetNativeVisibleEquationContentSegments(paragraph)) {
                    if (segment.EquationElement.IsNone || nativeFontMap.DrawnEquations.Contains(segment.EquationElement)) continue;
                    TryCreateNativeEquationRuns(segment, CreateNativeEquationSegmentRun(segment, paragraph), paragraph, NativeTableRunStyleDefaults.Empty,
                        nativeDefaults, nativeFontMap, out _);
                }
            }
        }

        // A paragraph with text boxes between its words writes its equations as text, except in a table cell and beside groups that are drawn whole.
        private static bool WritesNativeEquationsAsText(WordParagraph paragraph, WordSection section, WordPdfExportOptions? options) {
            OfficeXmlNode source = paragraph.Node();
            if (!source.HasDescendant(WordXml.W, "txbxContent")) return false;
            OfficeXmlNode owner = source.Ancestors().FirstOrDefault(node => node.IsW("tc") || node.IsW("txbxContent"));
            return !owner.IsW("tc") && GetNativeVisibleTextBoxes(paragraph, GetNativeRuns(paragraph)).Count > 0 &&
                (owner.IsW("txbxContent") || !DrawsNativeRunningGroupTextBoxes(GetNativePageSize(section, options), paragraph, section, options));
        }

        private readonly record struct NativeEquationLine(IReadOnlyList<WordEquationLayoutPiece> Pieces, OfficeMathExpression Expression, double Width, double FitWidth, double Indent) {
            /// <summary>Where the line's alignment point is, when it has one and the line holds a whole line of the document.</summary>
            internal double? AlignmentPoint { get; init; }
        }

        // Word lines up the marked operators of the lines the document itself breaks.
        private static void AlignNativeEquationLines(List<NativeEquationLine> lines) {
            if (lines.Count(line => line.AlignmentPoint.HasValue) < 2) return;
            double furthest = lines.Max(line => line.AlignmentPoint ?? 0D);
            for (int index = 0; index < lines.Count; index++) {
                if (lines[index].AlignmentPoint is { } point) lines[index] = lines[index] with { Indent = furthest - point };
            }
        }

        // In a line of text a bracket wider than the line gives way to its parts, which wrap like the other pieces.
        private static List<WordEquationLayoutPiece> BreakWidePieces(IReadOnlyList<WordEquationLayoutPiece> pieces, NativeEquationLayout layout, double available) {
            var fitting = new List<WordEquationLayoutPiece>();
            foreach (WordEquationLayoutPiece piece in pieces) {
                IReadOnlyList<WordEquationLayoutPiece> parts = layout.MeasureWidth(piece.Expression) > available + 0.01D ? piece.GetParts() : Array.Empty<WordEquationLayoutPiece>();
                if (parts.Count == 0) fitting.Add(piece);
                else fitting.AddRange(BreakWidePieces(parts, layout, available));
            }
            return fitting;
        }

        /// <summary>
        /// Fills the lines of a display equation as Word does: at the last relation that fits, otherwise at the last operator,
        /// with every continuation line indented. A bracket wider than its line breaks at the operators inside it.
        /// </summary>
        private static List<NativeEquationLine> BreakNativeDisplayEquation(IReadOnlyList<WordEquationLayoutPiece> pieces, NativeEquationLayout layout,
            double? available, double wrapIndent) {
            var lines = new List<NativeEquationLine>();
            // Manual breaks count only when the equation does not fit: then every one of them is taken, before the lines are filled.
            var authored = new List<(int Start, int End, NativeEquationLine Line)>();
            for (int start = 0; start < pieces.Count; start = authored[authored.Count - 1].End) {
                int end = start + 1;
                while (end < pieces.Count && !pieces[end].StartsLine) end++;
                authored.Add((start, end, Measure(start, end, 0D)));
            }
            bool TooWide(NativeEquationLine line) => available is { } bound && line.FitWidth > bound + 0.01D;
            bool wraps = authored.Any(line => TooWide(line.Line));
            foreach ((int first, int last, NativeEquationLine whole) in authored) {
                if (!TooWide(whole) && !(wraps && whole.Pieces.Skip(1).Any(piece => piece.HasManualBreak))) {
                    int point = first;
                    while (point < last && !pieces[point].IsAlignmentPoint) point++;
                    lines.Add(point == last ? whole : whole with { AlignmentPoint = point == first ? 0D : Measure(first, point, 0D).Width });
                    continue;
                }
                // Pieces that hold a bracket wider than its line give way to the parts of the bracket.
                List<WordEquationLayoutPiece> rest = whole.Pieces.ToList();
                bool continues = false;
                for (int start = 0; start < rest.Count;) {
                    double indent = continues && TooWide(whole) ? wrapIndent : 0D;
                    bool Fits(NativeEquationLine measured) => available is not { } limit || indent + measured.FitWidth <= limit + 0.01D;
                    while (!Fits(MeasureParts(rest, start, start + 1, indent)) && TakeApart(rest, start)) { }
                    int fits = start + 1, relation = -1;
                    NativeEquationLine line = MeasureParts(rest, start, fits, indent);
                    while (fits < rest.Count && !rest[fits].HasManualBreak) {
                        NativeEquationLine longer = MeasureParts(rest, start, fits + 1, indent);
                        if (!Fits(longer)) {
                            // A line that has hardly begun goes on into the bracket; any other leaves the bracket to the next line.
                            if (indent + line.Width <= wrapIndent && TakeApart(rest, fits)) continue;
                            break;
                        }
                        fits++;
                        line = longer;
                        // A relation close to the start, as in "y = ...", leaves the next line no better aligned.
                        if (fits < rest.Count && rest[fits].StartsRelation && indent + line.Width > wrapIndent) relation = fits;
                    }
                    if (relation > 0 && relation != fits && fits < rest.Count && !rest[fits].HasManualBreak) {
                        fits = relation;
                        line = MeasureParts(rest, start, fits, indent);
                    }
                    lines.Add(line);
                    start = fits;
                    continues = true;
                }

                NativeEquationLine MeasureParts(List<WordEquationLayoutPiece> parts, int from, int to, double indent) =>
                    MeasureLine(parts.GetRange(from, to - from), opens: from == 0 && first == 0, indent);
            }
            return lines;

            static bool TakeApart(List<WordEquationLayoutPiece> parts, int index) {
                IReadOnlyList<WordEquationLayoutPiece> inner = parts[index].GetParts();
                if (inner.Count == 0) return false;
                parts.RemoveAt(index);
                parts.InsertRange(index, inner);
                return true;
            }

            NativeEquationLine Measure(int from, int to, double indent) => MeasureLine(pieces.Skip(from).Take(to - from).ToArray(), from == 0, indent);

            NativeEquationLine MeasureLine(IReadOnlyList<WordEquationLayoutPiece> part, bool opens, double indent) {
                OfficeMathExpression[] row = part.Select((piece, index) => index == 0 && !opens ? piece.LineStart : piece.Expression).ToArray();
                OfficeMathExpression expression = row.Length == 1 ? row[0] : global::OfficeIMO.Drawing.OfficeMath.Row(row);
                double width = layout.MeasureWidth(expression);
                // Word fills the line as if the operator that opens it still had its space, unless the break before it is manual.
                double space = !opens && !part[0].HasManualBreak ? layout.MeasureWidth(part[0].Expression) - layout.MeasureWidth(part[0].LineStart) : 0D;
                double closing = part[part.Count - 1].ClosingBracket is { } bracket ? layout.MeasureWidth(bracket) : 0D;
                return new NativeEquationLine(part, expression, width, Math.Max(width, width + space - closing), indent);
            }
        }

        // Only an equation set to "center" centres each of its lines; the default centres them as a group.
        private static bool IsNativeEquationCentredByLine(WordParagraph paragraph) =>
            paragraph.Node().Child(WordXml.M, "oMathPara").Child(WordXml.M, "oMathParaPr").Child(WordXml.M, "jc").Attribute(WordXml.M, "val") == "center";

        private static double? ResolveNativeEquationWidth(WordParagraph paragraph, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            if (nativeDefaults.EquationWidth is not { } width) return null;
            PdfCore.PdfParagraphStyle style = CreateNativeParagraphStyle(paragraph, nativeDefaults, nativeFontMap);
            double available = width - style.IndentStart.ToPoints() - style.IndentEnd.ToPoints() - Math.Max(0D, style.FirstLineIndent.ToPoints());
            return available > 0D ? available : null;
        }

        /// <summary>The width a display equation may fill in a table cell: the cell's own width, or its columns in the stored grid, inside the margins.</summary>
        private static double? ResolveNativeCellEquationWidth(WordTable table, TableLayout layout, WordTableCell cell, int column, int columnSpan,
            PdfCore.PdfCellPadding? padding, NativeTableStyleDefaults cellStyleDefaults, double? fixedTableWidth, double? contentWidth) {
            // The lines of rotated text follow the height of the row, which is not known yet.
            if (GetNativeCellTextRotation(cell.TextDirection) != 0) return null;
            double? width = WordTableWidthNative.AbsoluteCellPoints(cell);
            if (width is not > 0D) width = layout.ColumnWidths.Skip(column).Take(columnSpan).Sum(value => (double)value);
            // A fixed table scales its columns to its own width.
            double grid = layout.ColumnWidths.Sum(value => (double)value);
            if (fixedTableWidth > 0D && grid > 0D) width *= fixedTableWidth / grid;
            if (width is not > 0D) width = contentWidth;
            double defaultMargin = ResolveNativeUndefinedCellMargin(table);
            (_, _, double? left, double? right) = ReadNativeTableCellMarginDefault(table.PropertiesNode().WChild("tblCellMar"));
            double available = (width ?? 0D)
                - (padding?.Left?.ToPoints() ?? left ?? cellStyleDefaults.CellPadding?.Left?.ToPoints() ?? defaultMargin)
                - (padding?.Right?.ToPoints() ?? right ?? cellStyleDefaults.CellPadding?.Right?.ToPoints() ?? defaultMargin);
            return available > 0D ? available : null;
        }

        // Multiple line spacing adds its share of the font's line below a tall formula, not a share of the formula's height.
        private static double ResolveNativeEquationLineShare(WordParagraph paragraph, NativeDocumentDefaults nativeDefaults) =>
            ResolveNativeParagraphLineSpacing(paragraph, GetNativeParagraphStyleDefaults(paragraph), nativeDefaults) is { Value: { } value, Rule: null or "auto" }
                ? value / 240D : 1D;

        // Math fonts put the bounds of their tallest glyphs in the Windows metrics; the horizontal header holds the line.
        private static double GetNativeMathLineHeight(OfficeOpenTypeLineMetrics metrics) =>
            metrics.HheaAscentRatio + metrics.HheaDescentRatio + metrics.HheaLineGapRatio;

        /// <summary>Turns the parts of one equation into inline drawings.</summary>
        private sealed class NativeEquationLayout {
            private readonly OfficeMathRenderOptions _options;
            private readonly PdfCore.PdfInlineEquation _source;
            private readonly NativeEquationRevision _revision;
            private readonly CancellationToken _cancellationToken;
            private readonly (string? Uri, string? DestinationName, string? Contents) _link;
            private readonly double _leading, _ascent, _descent, _extra;

            internal NativeEquationLayout(OfficeMathRenderOptions options, NativeFontMap fonts, PdfCore.PdfInlineEquation source, NativeEquationRevision revision,
                double lineShare, (string? Uri, string? DestinationName, string? Contents) link, CancellationToken cancellationToken) {
                _link = link;
                _options = options;
                _source = source;
                _revision = revision;
                _cancellationToken = cancellationToken;
                double fontSize = options.Font.Size;
                // The font's math leading is the white space above a formula.
                if (options.Fonts.TryResolveFaceForText("x", options.Font.FamilyName, out OfficeFontFace? face, OfficeFontFaceDescriptor.Regular, fontSize) &&
                    face!.Program is IOfficeMathFontProgram { MathConstants: { } constants })
                    _leading = Math.Max(0D, constants.GetValue(OfficeMathConstant.MathLeading)) * fontSize / constants.UnitsPerEm;
                if (fonts.MathLineMetrics is not { } line) return;
                _ascent = line.HheaAscentRatio * fontSize;
                _descent = line.HheaDescentRatio * fontSize;
                _extra = lineShare * GetNativeMathLineHeight(line) * fontSize;
            }

            internal double MeasureWidth(OfficeMathExpression expression) => OfficeMathRenderer.Measure(expression, _options, _cancellationToken).Width;

            /// <summary>Returns <see langword="false"/> when the math font lacks a character of the equation.</summary>
            internal bool TryDraw(OfficeMathExpression expression, string? text, double indent, double frameWidth, bool display, out PdfCore.PdfTextRun? run) {
                run = null;
                OfficeMathLayoutMetrics metrics = OfficeMathRenderer.Measure(expression, _options, _cancellationToken);
                if (!(metrics.Width > 0D) || !(metrics.Height > 0D)) return true;
                double ascent = metrics.Baseline - metrics.OverhangTop + _leading;
                double descent = Math.Max(0D, metrics.Height - metrics.Baseline - metrics.OverhangBottom);
                if (display) {
                    ascent = Math.Max(ascent, _ascent);
                    descent = Math.Max(descent, _descent);
                }
                if (display || descent > _descent) descent += _extra;
                ascent = Math.Max(ascent, 1D);
                // What a smash draws past its line is part of the drawing, but not of the frame that gives the line its height.
                double top = Math.Max(ascent, metrics.Baseline), bottom = Math.Max(descent, metrics.Height - metrics.Baseline);
                // The hair of slack keeps glyph frames inside whatever the rounding of the sums.
                const double Slack = 0.001D;
                var drawing = new OfficeDrawing(Math.Max(1D, Math.Max(frameWidth, indent + metrics.Width + Slack)), Math.Max(1D, top + bottom + Slack));
                OfficeMathRenderer.AddToDrawing(drawing, expression, indent, top - metrics.Baseline, _options, _cancellationToken);
                foreach (OfficeDrawingText token in drawing.Elements.OfType<OfficeDrawingText>()) {
                    if (string.IsNullOrWhiteSpace(token.RasterText)) continue;
                    if (!_options.Fonts.TryResolveFaceForText(token.RasterText, _options.Font.FamilyName, out OfficeFontFace? face,
                            OfficeFontFaceDescriptor.Regular, _options.Font.Size) ||
                        !string.Equals(face!.FamilyName, _options.Font.FamilyName, StringComparison.OrdinalIgnoreCase)) return false;
                }
                OfficeMathRenderer.UsePaintedGlyphs(drawing);
                if (_revision.Strikes > 0) Strike(drawing, indent, indent + metrics.Width, top);
                string? readable = string.IsNullOrWhiteSpace(text) ? null : text;
                run = PdfCore.PdfTextRun.Inline(new PdfCore.PdfInlineImage(drawing, OfficeLength.Points(drawing.Width), OfficeLength.Points(drawing.Height),
                    readable, OfficeLength.Points(Math.Min(0D, top - drawing.Height + bottom - descent))) {
                    EquationText = readable,
                    EquationSource = _source,
                    Link = _link,
                    HangingSpace = display ? 0D : MeasureTrailingSpace(drawing, metrics.Width)
                }.WithFrameMargin(0D, ascent - top, 0D, descent - bottom));
                return true;
            }

            // Word strikes the whole width of a deleted equation, and once more each row of its scripts, limits and fractions.
            // A moved one is struck twice.
            private void Strike(OfficeDrawing drawing, double left, double right, double baseline) {
                var rows = new List<(double Left, double Right, double Baseline, double Size)> { (left, right, baseline, _options.Font.Size) };
                foreach (OfficeDrawingText token in drawing.Elements.OfType<OfficeDrawingText>().Where(token => !string.IsNullOrWhiteSpace(token.RasterText) && token.Color != OfficeColor.Transparent).OrderBy(token => token.X)) {
                    double line = token.Y + token.Font.Size + token.BaselineOffset, size = token.Font.Size, end = token.X + token.Width;
                    if (Math.Abs(line - baseline) < 0.05D && Math.Abs(size - _options.Font.Size) < 0.05D) continue;
                    int row = rows.FindLastIndex(row => Math.Abs(row.Baseline - line) < 0.05D && Math.Abs(row.Size - size) < 0.05D && token.X - row.Right < size / 2D);
                    if (row > 0) rows[row] = rows[row] with { Right = Math.Max(rows[row].Right, end) };
                    else rows.Add((token.X, end, line, size));
                }
                foreach (var row in rows) for (int strike = 0; strike < _revision.Strikes; strike++) {
                    OfficeShape rule = OfficeShape.Line(0D, 0D, row.Right - row.Left, 0D);
                    rule.StrokeColor = _options.Color;
                    rule.StrokeWidth = row.Size * 0.05D;
                    drawing.AddShape(rule, row.Left, row.Baseline - row.Size * (0.225D + (_revision.Strikes - 1 - 2 * strike) * 0.043D));
                }
            }

            // The space an operator at the end of the part keeps to its right.
            private static double MeasureTrailingSpace(OfficeDrawing drawing, double width) => Math.Max(0D, width - drawing.Elements
                .Select(element => element is OfficeDrawingText text ? text.X + text.Width : element is OfficeDrawingShape shape ? shape.X + shape.Shape.Width : width)
                .DefaultIfEmpty(width).Max());
        }

        /// <summary>How the markup view draws an equation that was inserted, deleted or moved: in the reviewer's colour, struck when it is gone, twice when it moved.</summary>
        private readonly record struct NativeEquationRevision(OfficeColor? Color, int Strikes);

        // Word draws an inserted equation without the underline of inserted text.
        private static bool TryGetNativeEquationRevision(OfficeXmlNode equation, out NativeEquationRevision revision) {
            revision = default;
            OfficeXmlNode change = default;
            int runs = 0, inserted = 0, deleted = 0;
            // An equation without text, such as an operator between empty places, goes by the change around it.
            foreach (OfficeXmlNode run in equation.DescendantElements().Where(node => node.Is(WordXml.M, "r")).DefaultIfEmpty(equation)) {
                runs++;
                OfficeXmlNode found = run.Elements().FirstOrDefault(node => node.IsTrackedChangeContainer());
                if (found.IsNone) found = run.WChild("rPr").Elements().FirstOrDefault(IsNativeContentRevision);
                bool gone = found.Exists && !IsNativeInsertion(found);
                for (OfficeXmlNode ancestor = run.Parent; ancestor.Exists && !ancestor.IsW("p"); ancestor = ancestor.Parent) {
                    if (!ancestor.IsTrackedChangeContainer()) continue;
                    if (found.IsNone) found = ancestor;
                    gone |= !IsNativeInsertion(ancestor);
                }
                if (found.IsNone) continue;
                if (change.IsNone) change = found;
                if (gone) deleted++;
                else inserted++;
            }
            if (change.IsNone) return true;
            if (inserted != runs && deleted != runs) return false;
            revision = new NativeEquationRevision(OfficeColor.Parse(GetNativeRevisionColor(change), OfficeColorSyntax.Hex),
                deleted == 0 ? 0 : IsNativeMove(change) ? 2 : 1);
            return true;
        }

        private static bool IsNativeInsertion(OfficeXmlNode revision) => revision.IsW("ins") || revision.IsW("moveTo");

        // Word sizes an equation by the formatting of its own math runs, and colours each part by its own.
        private static NativeResolvedTextStyle ResolveNativeEquationStyle(OfficeXmlNode mathRun, WordParagraph sourceRun, WordParagraph paragraph,
            NativeTableRunStyleDefaults tableRunStyle, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            // The mark of a tracked change inside the formula holds the run's formatting.
            if (mathRun.Elements().FirstOrDefault(node => node.IsTrackedChangeContainer()) is { Exists: true } tracked) mathRun = tracked;
            WordParagraph source = mathRun.Exists ? paragraph._document.RunView(paragraph.Node(), mathRun) : sourceRun;
            return ResolveNativeTextRunStyle(source, tableRunStyleDefaults: tableRunStyle, nativeDefaults: nativeDefaults, nativeFontMap: nativeFontMap);
        }
    }
}
