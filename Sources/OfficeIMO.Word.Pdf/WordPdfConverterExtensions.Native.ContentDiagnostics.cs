using System.Globalization;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        /// <summary>
        /// Reports document content the PDF does not show as Word does: comments, which are never
        /// drawn; equations that keep their linear text; and
        /// section and inline features the layout does not draw as Word does (page borders made of pictures,
        /// vertical text, symbols without a Unicode character, scaled or skewed shadows, ink, unread graphics, ruby and
        /// East Asian run layout).
        /// </summary>
        private static void ReportNativeContentFidelity(WordDocument document, WordPdfExportOptions options) {
            if (document.DocumentNode().IsNone) return;
            ReportNativeOmittedComments(document, options);
            ReportNativeSectionDecorations(document, options);
            ReportNativeUnrenderedInlineContent(document, options);
        }

        private static void ReportNativeSectionDecorations(WordDocument document, WordPdfExportOptions options) {
            int borders = 0, justifiedColumns = 0, verticalText = 0;
            var borderStyles = new List<string>();
            foreach (WordSection section in document.Sections) {
                OfficeXmlNode properties = section.Node();
                string[] undrawn = GetNativeUndrawnPageBorders(GetNativePageBorders(section)).ToArray();
                if (undrawn.Length > 0) borders++;
                borderStyles.AddRange(undrawn);
                if (section.VerticalAlignment == OfficeSectionVerticalAlignment.Justified && HasNativeTextColumns(section)) justifiedColumns++;
                if (properties.WChild("textDirection").WAttr("val") is string direction && direction is not ("lrTb" or "tb")) verticalText++;
            }

            if (borders > 0) {
                AddNativeExportWarning(options, "content-approximated", "page borders",
                    Count(borders) + " section(s) have art page borders made of pictures (" + string.Join(", ", borderStyles.Distinct().Take(10)) + "), which the PDF draws as a thin line.");
            }
            if (justifiedColumns > 0) {
                AddNativeExportWarning(options, "content-approximated", "section vertical alignment",
                    Count(justifiedColumns) + " section(s) justify text columns vertically; their paragraphs keep their own spacing.");
            }
            if (verticalText > 0) {
                AddNativeExportWarning(options, "content-approximated", "section text direction",
                    Count(verticalText) + " section(s) use a vertical or rotated text direction; their text is laid out horizontally.");
            }
        }

        private static void ReportNativeUnrenderedInlineContent(WordDocument document, WordPdfExportOptions options) {
            int symbols = 0, ink = 0, unknownGraphics = 0, extendedCharts = 0, ruby = 0, eastAsianLayout = 0, fittedText = 0, shadows = 0;
            foreach (OfficeXmlNode root in EnumerateNativeRevisionRoots(document)) {
                foreach (OfficeXmlNode element in EnumerateNativeSelectedElements(root)) {
                    if (element.IsW("sym")) {
                        if (!TryMapNativeSymbol(element, out _) && IsNativeContentVisibleInView(document, element)) symbols++;
                    } else if (element.LocalName == "contentPart" && element.NamespaceUri is WordInkNamespaceUri or Word2010NamespaceUri) {
                        if (IsNativeContentVisibleInView(document, element)) ink++;
                    } else if (element.Is(WordXml.A, "graphicData")) {
                        string uri = element.Attr("uri") ?? string.Empty;
                        if (IsNativeRenderedGraphicData(uri) || !IsNativeContentVisibleInView(document, element)) continue;
                        if (uri.IndexOf("/chartex", StringComparison.Ordinal) >= 0) extendedCharts += WordConverterNodes.DrawingOwnsChart(element.Ancestor(WordXml.W, "drawing")) ? 0 : 1;
                        else unknownGraphics++;
                    } else if (element.IsW("ruby")) {
                        if (IsNativeContentVisibleInView(document, element)) ruby++;
                    } else if (element.IsW("eastAsianLayout")) {
                        if ((WordXml.ParseBoolean(element.WAttr("vert")) == true || WordXml.ParseBoolean(element.WAttr("combine")) == true) &&
                            IsNativeContentVisibleInView(document, element)) eastAsianLayout++;
                    } else if (element.IsW("fitText")) {
                        if (WordXml.ParseInt32(element.WAttr("val")) is > 0 && IsNativeContentVisibleInView(document, element)) fittedText++;
                    } else if (element.Is(WordXml.Wps, "spPr")) {
                        if (HasNativeReshapedShadow(element) && IsNativeContentVisibleInView(document, element)) shadows++;
                    }
                }
            }

            if (symbols > 0) {
                AddNativeExportWarning(options, "content-omitted", "symbols",
                    Count(symbols) + " symbol character(s) from symbol fonts such as Wingdings 2 or Wingdings 3 have no known Unicode character and are not drawn.");
            }
            if (ink > 0) {
                AddNativeExportWarning(options, "native-body-element-unsupported", "ink",
                    Count(ink) + " ink drawing(s) are not drawn.");
            }
            if (unknownGraphics > 0) {
                AddNativeExportWarning(options, "native-body-element-unsupported", "graphics",
                    Count(unknownGraphics) + " graphic object(s) of a kind the PDF export does not read are not drawn.");
            }
            if (extendedCharts > 0) {
                AddNativeExportWarning(options, OfficeDiagnosticCodes.UnsupportedChart, "charts",
                    Count(extendedCharts) + " chart(s) of the newer chart types (such as maps) have no fallback picture and are not drawn.");
            }
            if (ruby > 0) {
                AddNativeExportWarning(options, "content-omitted", "ruby",
                    Count(ruby) + " phonetic guide(s) (ruby) are drawn as their base text only; the guide text above it is not drawn.");
            }
            if (eastAsianLayout > 0) {
                AddNativeExportWarning(options, "content-approximated", "east Asian layout",
                    Count(eastAsianLayout) + " run(s) with vertical or combined characters are drawn as ordinary horizontal text.");
            }
            if (fittedText > 0) {
                AddNativeExportWarning(options, "content-approximated", "fit text",
                    Count(fittedText) + " run(s) fitted to a set width are drawn at their natural width.");
            }
            if (shadows > 0) WarnNativeReshapedShadows(options, shadows);
        }

        private static void WarnNativeReshapedShadows(WordPdfExportOptions options, int shadows) =>
            AddNativeExportWarning(options, "content-approximated", "shape shadows",
                Count(shadows) + " shape(s) have a scaled or skewed shadow, which the PDF draws in the size and form of the shape.");

        private const string WordInkNamespaceUri = "http://schemas.microsoft.com/office/word/2010/wordprocessingInk";
        private const string Word2010NamespaceUri = "http://schemas.microsoft.com/office/word/2010/wordml";

        private static bool IsNativeRenderedGraphicData(string uri) => uri is
            "http://schemas.openxmlformats.org/drawingml/2006/picture" or
            "http://schemas.openxmlformats.org/drawingml/2006/chart" or
            "http://schemas.openxmlformats.org/drawingml/2006/diagram" or
            "http://schemas.microsoft.com/office/word/2010/wordprocessingShape" or
            "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" or
            "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";

        private static string Count(int count) => count.ToString(CultureInfo.InvariantCulture);

        /// <summary>
        /// The elements under <paramref name="root"/> as Word shows them: of each
        /// <c>mc:AlternateContent</c> only the branch that is drawn, and no extension lists.
        /// </summary>
        private static IEnumerable<OfficeXmlNode> EnumerateNativeSelectedElements(OfficeXmlNode root) {
            var pending = new Stack<OfficeXmlNode>();
            pending.Push(root);
            while (pending.Count > 0) {
                OfficeXmlNode node = pending.Pop();
                for (OfficeXmlNode child = node.LastChild; !child.IsNone; child = child.PreviousSibling) {
                    if (child.Is(WordXml.Mc, "AlternateContent")) {
                        OfficeXmlNode branch = WordAlternateContentResolver.SelectBranch(child);
                        if (branch.Exists) pending.Push(branch);
                        continue;
                    }
                    if (child.LocalName == "extLst") continue;
                    // A property change keeps the previous properties, which are not drawn.
                    if (child.NamespaceId == WordXml.W && child.LocalName is "rPrChange" or "pPrChange" or "sectPrChange" or
                        "tblPrChange" or "tblPrExChange" or "trPrChange" or "tcPrChange" or "numberingChange") continue;
                    yield return child;
                    pending.Push(child);
                }
            }
        }

        private static void ReportNativeOmittedComments(WordDocument document, WordPdfExportOptions options) {
            OfficeXmlNode comments = document.CommentsNode();
            if (comments.IsNone) return;
            NativeReviewMarkup? markup = CurrentNativeReviewMarkup;
            int shown = markup?.ShownCommentCount ?? 0;
            int count = comments.WElements("comment").Count() - shown;
            if (count <= 0) return;

            string message = count.ToString(CultureInfo.InvariantCulture) + " comment(s), replies included, are not shown in the PDF.";
            // Word for Mac draws no balloon for some comments, in any view.
            int hidden = System.Math.Min(count, NativeReviewMarkup.CountCommentsWithoutBalloon(document, markup, options.WordEdition));
            if (hidden > 0)
                message += " " + hidden.ToString(CultureInfo.InvariantCulture) +
                    " of them cross a table boundary or end before the text of a later paragraph, and Word for Mac draws no balloon for such a comment.";
            int remaining = count - hidden;
            // With AllMarkup selected, every comment the pane can show is shown, so the rest sit where the pane has no anchor.
            if (remaining > 0 && (shown > 0 || options.Markup == WordPdfMarkupView.AllMarkup))
                message += " The markup pane shows comments on body text; comments in headers, footers and notes are left out.";
            else if (remaining > 0)
                message += " The commented text is kept without the comment balloons; set Markup to AllMarkup to show them in the markup pane.";
            AddNativeExportWarning(options, "comments-omitted", "comments", message);
        }

        private static void ReportNativeLinearEquations(WordDocument document, WordPdfExportOptions options, NativeFontMap nativeFontMap) {
            int count = 0;
            foreach (OfficeXmlNode root in EnumerateNativeRevisionRoots(document)) {
                // Only the compatibility branch the renderer selects; an equation in an unused Choice is not written.
                foreach (OfficeXmlNode element in EnumerateNativeSelectedElements(root)) {
                    if (!element.Is(WordXml.M, "oMath") || IsNestedNativeEquation(element)) continue;
                    if (!IsNativeContentVisibleInView(document, element) || IsNativeHiddenEquation(document, element)) continue;
                    if (nativeFontMap.DrawnEquations.Contains(element) || nativeFontMap.DrawnEquations.Contains(element.Parent)) continue;
                    // An equation without linear text is reported by the unsupported-equation diagnostics.
                    if (string.IsNullOrWhiteSpace(WordConverterNodes.MathText(element))) continue;
                    count++;
                }
            }
            if (count == 0) return;

            string message = count.ToString(CultureInfo.InvariantCulture) +
                " equation(s) are written as linear text (for example x^(2) and (a)/(b))" + (nativeFontMap.MathFonts == null
                    ? " because no math font, such as Cambria Math or STIX Two Math, is available to the export."
                    : ": equations beside text boxes, those with shown revisions, those with very large matrices and those whose characters the math font lacks are not typeset.");
            AddNativeExportWarning(options, "native-equation-linear-text", "equations", message);
        }

        private static void ReportNativeUnsupportedHyphenation(NativeHyphenation? hyphenation, WordPdfExportOptions options) {
            if (hyphenation == null || hyphenation.UnsupportedLanguages.Count == 0) return;
            AddNativeExportWarning(options, "automatic-hyphenation-unavailable", "hyphenation",
                "The document hyphenates automatically, but no hyphenation patterns are available for " +
                string.Join(", ", hyphenation.UnsupportedLanguages) + "; words in that text are not hyphenated, so lines can break differently than in Word.");
        }

        private static bool IsNestedNativeEquation(OfficeXmlNode equation) {
            for (OfficeXmlNode ancestor = equation.Parent; !ancestor.IsNone; ancestor = ancestor.Parent) {
                if (ancestor.Is(WordXml.M, "oMath")) return true;
            }
            return false;
        }

        private static bool IsNativeContentVisibleInView(WordDocument document, OfficeXmlNode element) {
            // Hidden text is not drawn in either view.
            if (IsNativeHiddenRunContent(document, element)) return false;
            if (ShowsNativeRevisionMarkup) return true;
            for (OfficeXmlNode ancestor = element.Parent; !ancestor.IsNone; ancestor = ancestor.Parent) {
                if (ancestor.IsTrackedChangeContainer() && ancestor.LocalName is "del" or "moveFrom") return false;
            }
            return true;
        }
    }
}
