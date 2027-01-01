using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        // Native line-count spacing can multiply two valid Int32 values beyond the physical length range.
        // Reject malformed layout data before constructing the PDF style or starting pagination.
        private static OfficeLength NativeSpacingLength(double points, bool before) {
            try { return OfficeLength.Points(points); }
            catch (Exception error) when (error is OverflowException or ArgumentOutOfRangeException) {
                string source = before ? "Initial paragraph spacing" : "Paragraph spacing after";
                throw new InvalidDataException(source + " exceeds the supported PDF layout range.", error);
            }
        }

        private const double NativeAutomaticParagraphSpacing = 14D;

        // The first paragraph of the body, or of a header or footer.
        private static bool IsNativeFirstStoryParagraph(WordParagraph paragraph) {
            OfficeXmlNode node = paragraph.Node();
            if (node.IsNone || paragraph._document == null) return false;
            OfficeXmlNode story = node.Ancestor(WordXml.W, "hdr");
            if (story.IsNone) story = node.Ancestor(WordXml.W, "ftr");
            if (story.IsNone) story = paragraph._document.BodyNode();
            return node == story.ModelDescendants("p").FirstOrDefault();
        }

        private static PdfCore.PdfParagraphStyle CreateNativeParagraphStyle(WordParagraph paragraph) =>
            CreateNativeParagraphStyle(paragraph, GetNativeDocumentDefaults(paragraph._document));

        private static PdfCore.PdfParagraphStyle CreateNativeParagraphStyle(
            WordParagraph paragraph,
            NativeDocumentDefaults nativeDefaults,
            NativeFontMap? nativeFontMap = null) {
            NativeParagraphStyleDefaults styleDefaults = GetNativeParagraphStyleDefaults(paragraph);
            var style = new PdfCore.PdfParagraphStyle {
                AllowFirstLineOverlapWithRunningFooter = nativeDefaults.RunningContentContext == null,
                FitIndentsToFrame = true
            };
            double fontSize = ResolveNativeParagraphEffectiveFontSize(paragraph, nativeDefaults, styleDefaults);
            double naturalLineHeight = ResolveNativeParagraphSingleLineHeight(paragraph, nativeDefaults, styleDefaults, nativeFontMap: nativeFontMap);
            NativeLineSpacing lineSpacing = ResolveNativeParagraphLineSpacing(paragraph, styleDefaults, nativeDefaults);
            double lineHeight = lineSpacing.Resolve(fontSize, naturalLineHeight) ?? nativeDefaults.ParagraphLineHeight;
            style.FontSize = global::OfficeIMO.OfficeLength.Points(ResolveNativeParagraphLayoutFontSize(paragraph, nativeDefaults, styleDefaults));
            style.LayoutLineSpacing = lineSpacing.ToPdfLineSpacing(naturalLineHeight);
            OfficeXmlNode directSpacing = paragraph.Node().WChild("pPr").WChild("spacing");
            var spacingInLines = ResolveNativeParagraphSpacingInLines(paragraph, styleDefaults, nativeDefaults);
            NativeParagraphSpacing resolvedSpacing = ResolveNativeParagraphSpacing(paragraph, styleDefaults, nativeDefaults);
            if (resolvedSpacing.BeforeAuto == true) {
                // Automatic (HTML) spacing replaces the authored value. Word omits it
                // before the first paragraph of the document, header or footer.
                style.SpacingBefore = NativeSpacingLength(IsNativeFirstStoryParagraph(paragraph) || IsNativeAdjacentListItem(paragraph, next: false)
                    ? 0D : NativeAutomaticParagraphSpacing, before: true);
            } else if (spacingInLines.Before.HasValue) {
                style.SpacingBefore = NativeSpacingLength(spacingInLines.Before.Value, before: true);
            } else if (paragraph.SpacingBefore.HasValue) {
                style.SpacingBefore = paragraph.SpacingBefore.Value;
            } else if (GetNativeSpacingBeforePoints(directSpacing, fontSize, lineHeight) is { } directSpacingBefore) {
                style.SpacingBefore = NativeSpacingLength(directSpacingBefore, before: true);
            } else if (styleDefaults.SpacingBefore.HasValue) {
                style.SpacingBefore = NativeSpacingLength(styleDefaults.SpacingBefore.Value, before: true);
            } else if (nativeDefaults.ParagraphSpacingBeforeDeclared) {
                style.SpacingBefore = NativeSpacingLength(nativeDefaults.ParagraphSpacingBefore, before: true);
            }

            if (resolvedSpacing.AfterAuto == true) {
                style.SpacingAfter = NativeSpacingLength(IsNativeAdjacentListItem(paragraph, next: true) ? 0D : NativeAutomaticParagraphSpacing, before: false);
            } else if (spacingInLines.After.HasValue) {
                style.SpacingAfter = NativeSpacingLength(spacingInLines.After.Value, before: false);
            } else if (paragraph.SpacingAfter.HasValue) {
                style.SpacingAfter = paragraph.SpacingAfter.Value;
            } else if (GetNativeSpacingAfterPoints(directSpacing, fontSize, lineHeight) is { } directSpacingAfter) {
                style.SpacingAfter = NativeSpacingLength(directSpacingAfter, before: false);
            } else if (styleDefaults.SpacingAfter.HasValue) {
                style.SpacingAfter = NativeSpacingLength(styleDefaults.SpacingAfter.Value, before: false);
            }

            (double? Left, double? Right, double? FirstLine) defaultIndentation = GetNativeDefaultParagraphIndentation(paragraph._document);
            if (paragraph.IndentStart.HasValue) {
                style.IndentStart = paragraph.IndentStart.Value;
            } else if ((styleDefaults.LeftIndent ?? defaultIndentation.Left) is { } leftIndent) {
                style.IndentStart = global::OfficeIMO.OfficeLength.Points(leftIndent);
            }

            if (paragraph.IndentEnd.HasValue) {
                style.IndentEnd = paragraph.IndentEnd.Value;
            } else if ((styleDefaults.RightIndent ?? defaultIndentation.Right) is { } rightIndent) {
                style.IndentEnd = global::OfficeIMO.OfficeLength.Points(rightIndent);
            }

            if (paragraph.FirstLineIndent.HasValue) {
                style.FirstLineIndent = paragraph.FirstLineIndent.Value;
            } else if ((styleDefaults.FirstLineIndent ?? defaultIndentation.FirstLine) is { } firstLineIndent) {
                style.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(firstLineIndent);
            }

            if (paragraph.HangingIndent.HasValue) {
                double hangingIndent = paragraph.HangingIndent.Value.ToPoints();
                style.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(-hangingIndent);
            }

            style.LineHeight = lineHeight;
            if (nativeDefaults.DefaultTabStopWidth.HasValue) {
                style.DefaultTabStopWidth = global::OfficeIMO.OfficeLength.Points(nativeDefaults.DefaultTabStopWidth.Value);
            }

            if (resolvedSpacing.AfterAuto != true && !spacingInLines.After.HasValue && !paragraph.SpacingAfter.HasValue &&
                GetNativeSpacingAfterPoints(directSpacing, fontSize, lineHeight) == null &&
                !styleDefaults.SpacingAfter.HasValue) {
                style.SpacingAfter = NativeSpacingLength(nativeDefaults.ParagraphSpacingAfter, before: false);
            }

            foreach (PdfCore.PdfTabStop tabStop in ResolveNativeParagraphTabStops(
                paragraph, style.IndentStart.ToPoints(), style.FirstLineIndent.ToPoints(), style.IndentEnd.ToPoints())) {
                style.AddTabStop(tabStop);
            }

            style.KeepTogether = ReadNativeDirectParagraphOnOff(paragraph, "keepLines") ?? styleDefaults.KeepTogether ?? false;
            style.KeepTogetherOverflow = UsesModernNativeWordLayout(paragraph._document)
                ? PdfCore.PdfKeepTogetherOverflowBehavior.SplitAcrossPages : PdfCore.PdfKeepTogetherOverflowBehavior.SplitAcrossFrames;
            style.KeepWithNext = ReadNativeDirectParagraphOnOff(paragraph, "keepNext") ?? styleDefaults.KeepWithNext ?? false;
            // Word divides a group of kept paragraphs inside one of them; since Word 2013 also where that paragraph would fit.
            style.KeepWithNextSplit = UsesModernNativeWordLayout(paragraph._document)
                ? PdfCore.PdfKeepWithNextSplit.LastLines : PdfCore.PdfKeepWithNextSplit.WhereLinesEnd;
            style.WidowControl = ReadNativeDirectParagraphOnOff(paragraph, "widowControl") ?? styleDefaults.WidowControl ?? nativeDefaults.ParagraphWidowControl;
            style.SuppressLineNumbers = ReadNativeDirectParagraphOnOff(paragraph, "suppressLineNumbers") ?? styleDefaults.SuppressLineNumbers ?? false;
            ApplyNativeParagraphJustification(style, paragraph);
            return style;
        }

        private static bool ShouldSuppressNativeContextualSpacingAfter(WordParagraph paragraph, WordParagraph? nextParagraph) {
            nextParagraph ??= GetNativeFollowingParagraph(paragraph);
            if (nextParagraph == null && EndsNativeTableRow(paragraph.Node())) {
                return UsesNativeContextualSpacing(paragraph) && HasNativeTableRowMarkStyle(paragraph);
            }
            if (nextParagraph == null ||
                paragraph.IsPageBreak ||
                nextParagraph.IsPageBreak ||
                HasNativePageBreakBefore(nextParagraph)) {
                return false;
            }

            return UsesNativeContextualSpacing(paragraph) &&
                   string.Equals(
                       GetNativeParagraphStyleIdentity(paragraph),
                       GetNativeParagraphStyleIdentity(nextParagraph),
                       StringComparison.Ordinal);
        }

        // Automatic (HTML) spacing separates a list from its surroundings, not the
        // items of the list from each other.
        private static bool IsNativeAdjacentListItem(WordParagraph paragraph, bool next) {
            if (!paragraph.IsListItem) return false;
            OfficeXmlNode sibling = next ? paragraph.Node().NextSibling : paragraph.Node().PreviousSibling;
            return sibling.IsW("p") && paragraph._listNumberId is { } list && paragraph._document.ParagraphView(sibling)._listNumberId == list;
        }

        private static bool UsesNativeContextualSpacing(WordParagraph paragraph) =>
            ReadNativeDirectParagraphOnOff(paragraph, "contextualSpacing") ??
            GetNativeParagraphStyleDefaults(paragraph).ContextualSpacing ?? false;

        private static bool ShouldSuppressNativeContextualSpacingBefore(WordParagraph paragraph) {
            if (HasNativePageBreakBefore(paragraph) || paragraph.IsPageBreak) return false;
            OfficeXmlNode previous = GetNativePrecedingParagraph(paragraph.Node(), out bool followsRow);
            if (followsRow) return UsesNativeContextualSpacing(paragraph) && HasNativeTableRowMarkStyle(paragraph);
            if (previous.IsNone || !UsesNativeContextualSpacing(paragraph)) return false;
            var previousParagraph = paragraph._document.ParagraphView(previous);
            return !previousParagraph.IsPageBreak && string.Equals(
                GetNativeParagraphStyleIdentity(paragraph), GetNativeParagraphStyleIdentity(previousParagraph), StringComparison.Ordinal);
        }

        // Word compares paragraphs in document order: the paragraph before a table with the first one in it, and the
        // last paragraph of a cell with the first one of the next cell. The mark that ends a row stands between its last
        // cell and what follows, and has the default paragraph style.
        private static bool HasNativeTableRowMarkStyle(WordParagraph paragraph) => string.Equals(GetNativeParagraphStyleIdentity(paragraph),
            GetNativeParagraphStyleIdentity(paragraph._document, null), StringComparison.Ordinal);

        private static bool EndsNativeTableRow(OfficeXmlNode paragraph) => GetNativeAdjacentBlock(paragraph, forward: true).IsNone &&
            GetNativeBlockContainer(paragraph) is var cell && cell.IsW("tc") && GetNativeAdjacentBlock(cell, forward: true).IsNone;

        private static WordParagraph? GetNativeFollowingParagraph(WordParagraph paragraph) {
            OfficeXmlNode next = GetNativeAdjacentBlock(paragraph.Node(), forward: true);
            if (next.IsW("tbl")) next = FindNativeEdgeBlock(FindNativeEdgeBlock(FindNativeEdgeBlock(next, forward: true), forward: true), forward: true);
            return next.IsW("p") ? paragraph._document.ParagraphView(next) : null;
        }

        private static OfficeXmlNode GetNativePrecedingParagraph(OfficeXmlNode paragraph, out bool followsRow) {
            OfficeXmlNode previous = GetNativeAdjacentBlock(paragraph, forward: false), cell = GetNativeBlockContainer(paragraph);
            if (previous.IsNone && cell.IsW("tc")) {
                previous = GetNativeAdjacentBlock(cell, forward: false);
                if (previous.IsW("tc")) previous = FindNativeEdgeBlock(previous, forward: false);
                else {
                    OfficeXmlNode row = GetNativeBlockContainer(cell);
                    previous = GetNativeAdjacentBlock(row, forward: false);
                    if (previous.IsNone) previous = GetNativeAdjacentBlock(GetNativeBlockContainer(row), forward: false);
                }
            }
            followsRow = previous.IsW("tr") || previous.IsW("tbl");
            return previous.IsW("p") ? previous : default;
        }

        // Content controls and custom XML around paragraphs, rows and cells, and the bookmarks between them, take no part in the layout.
        private static bool IsNativeBlockWrapper(OfficeXmlNode node) => node.IsW("sdt") || node.IsW("sdtContent") || node.IsW("customXml");

        private static OfficeXmlNode GetNativeBlockContainer(OfficeXmlNode node) {
            OfficeXmlNode container = node.Parent;
            while (IsNativeBlockWrapper(container)) container = container.Parent;
            return container;
        }

        private static OfficeXmlNode GetNativeAdjacentBlock(OfficeXmlNode node, bool forward) {
            for (; !node.IsNone; node = node.Parent) {
                for (OfficeXmlNode sibling = Next(node); !sibling.IsNone; sibling = Next(sibling)) {
                    OfficeXmlNode block = AsNativeBlock(sibling, forward);
                    if (!block.IsNone) return block;
                }
                if (!IsNativeBlockWrapper(node.Parent)) break;
            }
            return default;

            OfficeXmlNode Next(OfficeXmlNode item) => forward ? item.NextSibling : item.PreviousSibling;
        }

        private static OfficeXmlNode FindNativeEdgeBlock(OfficeXmlNode container, bool forward) {
            IEnumerable<OfficeXmlNode> children = container.Elements();
            return (forward ? children : children.Reverse()).Select(child => AsNativeBlock(child, forward)).FirstOrDefault(block => !block.IsNone);
        }

        private static OfficeXmlNode AsNativeBlock(OfficeXmlNode node, bool forward) =>
            node.IsW("p") || node.IsW("tbl") || node.IsW("tr") || node.IsW("tc") ? node : IsNativeBlockWrapper(node) ? FindNativeEdgeBlock(node, forward) : default;

        private static string GetNativeParagraphStyleIdentity(WordParagraph paragraph) =>
            GetNativeParagraphStyleIdentity(paragraph._document, paragraph.StyleId);

        private static string GetNativeParagraphStyleIdentity(WordDocument document, string? styleId) {
            IReadOnlyList<OfficeXmlNode> styleChain = GetNativeParagraphStyleChain(document, styleId);
            if (styleChain.Count > 0) {
                return styleChain[styleChain.Count - 1].WAttr("styleId") ?? string.Empty;
            }

            return styleId ?? string.Empty;
        }

        private static bool IsNativeRenderableTextTabStop(string alignment) =>
            alignment != "bar" &&
            alignment != "clear";

        private static bool IsNativeRenderableTextTabStop(WordTabAlignment alignment) =>
            IsNativeRenderableTextTabStop(alignment.ToOpenXmlToken());

        private static double ResolveNativeParagraphLineHeight(WordParagraph paragraph, double fontSize) =>
            ResolveNativeParagraphLineHeight(paragraph, fontSize, GetNativeDocumentDefaults(paragraph._document));

        private static double ResolveNativeParagraphLineHeight(WordParagraph paragraph, double fontSize, NativeDocumentDefaults nativeDefaults) {
            return ResolveNativeParagraphLineHeight(paragraph, fontSize, nativeDefaults, GetNativeParagraphStyleDefaults(paragraph));
        }

        private static double ResolveNativeParagraphFontSize(WordParagraph paragraph, NativeDocumentDefaults nativeDefaults, NativeParagraphStyleDefaults styleDefaults) =>
            paragraph.NativeFontSizePoints.HasValue && paragraph.NativeFontSizePoints.Value > 0
                ? paragraph.NativeFontSizePoints.Value
                : styleDefaults.FontSize ?? nativeDefaults.FontSize;

        private static double ResolveNativeParagraphEffectiveFontSize(WordParagraph paragraph, NativeDocumentDefaults nativeDefaults, NativeParagraphStyleDefaults styleDefaults) =>
            ResolveNativeParagraphEffectiveFontSize(paragraph, nativeDefaults, styleDefaults, NativeTableRunStyleDefaults.Empty);

        private static double ResolveNativeParagraphEffectiveFontSize(WordParagraph paragraph, NativeDocumentDefaults nativeDefaults, NativeParagraphStyleDefaults styleDefaults, NativeTableRunStyleDefaults tableRunStyleDefaults) {
            double fontSize = ResolveNativeParagraphFontSize(paragraph, nativeDefaults, styleDefaults);
            List<WordParagraph> runs = GetNativeRuns(paragraph);
            if (runs.Count == 0 && !string.IsNullOrWhiteSpace(paragraph.Text)) {
                NativeResolvedTextStyle paragraphTextStyle = ResolveNativeTextRunStyle(paragraph, tableRunStyleDefaults: tableRunStyleDefaults, nativeDefaults: nativeDefaults);
                if (paragraphTextStyle.FontSize.HasValue && paragraphTextStyle.FontSize.Value > fontSize) {
                    fontSize = paragraphTextStyle.FontSize.Value;
                }
            }

            foreach (WordParagraph run in runs) {
                if (!IsNativeParagraphMetricBearingRun(run, paragraph, nativeDefaults.NoteContentSection != null)) {
                    continue;
                }

                NativeResolvedTextStyle runTextStyle = ResolveNativeTextRunStyle(run, paragraph, tableRunStyleDefaults, nativeDefaults);
                if (runTextStyle.FontSize.HasValue && runTextStyle.FontSize.Value > fontSize) {
                    fontSize = runTextStyle.FontSize.Value;
                }
            }

            return fontSize;
        }

        private static double ResolveNativeParagraphLineHeight(
            WordParagraph paragraph,
            double fontSize,
            NativeDocumentDefaults nativeDefaults,
            NativeParagraphStyleDefaults styleDefaults,
            NativeFontMap? nativeFontMap = null) {
            double naturalLineHeight = ResolveNativeParagraphSingleLineHeight(
                paragraph,
                nativeDefaults,
                styleDefaults,
                nativeFontMap: nativeFontMap);
            return ResolveNativeParagraphLineSpacing(paragraph, styleDefaults, nativeDefaults)
                .Resolve(fontSize, naturalLineHeight) ?? nativeDefaults.ParagraphLineHeight;
        }

        private static double ResolveNativeParagraphSingleLineHeight(
            WordParagraph paragraph,
            NativeDocumentDefaults nativeDefaults,
            NativeParagraphStyleDefaults styleDefaults,
            NativeTableRunStyleDefaults tableRunStyleDefaults = default,
            NativeFontMap? nativeFontMap = null) {
            if (nativeFontMap?.MathLineMetrics is { } mathLine && ResolveNativeDisplayMathAlign(paragraph) != null)
                return GetNativeMathLineHeight(mathLine);
            if (UsesNativeWordPerfectLineHeight(paragraph._document))
                return ResolveNativeWordPerfectLineHeight(paragraph, nativeDefaults, styleDefaults, tableRunStyleDefaults, nativeFontMap);
            List<WordParagraph> runs = GetNativeRuns(paragraph);
            double? lineHeight = null;
            foreach (WordParagraph run in runs) {
                if (!IsNativeParagraphMetricBearingRun(run, paragraph, nativeDefaults.NoteContentSection != null)) {
                    continue;
                }

                // This is the floor shared by every line. The PDF layout grows each
                // line to the ascent and descent of the faces actually on that line.
                lineHeight = Math.Min(
                    lineHeight ?? double.PositiveInfinity,
                    ResolveNativeRunSingleLineHeight(run, nativeDefaults, styleDefaults, tableRunStyleDefaults, nativeFontMap));
            }

            if (lineHeight.HasValue) return lineHeight.Value;
            OfficeXmlNode markProperties = paragraph.Node().WChild("pPr").WChild("rPr");
            NativeCharacterStyleDefaults markStyle = GetNativeCharacterStyleDefaults(paragraph._document, markProperties);
            return ResolveNativeWordSingleLineHeight(
                nativeFontMap,
                ResolveNativeToggle(ReadNativeOnOff(markProperties.WChild("b")), markStyle.Bold, styleDefaults.Bold, tableRunStyleDefaults.Bold, nativeDefaults.RunStyle.Bold),
                ResolveNativeToggle(ReadNativeOnOff(markProperties.WChild("i")), markStyle.Italic, styleDefaults.Italic, tableRunStyleDefaults.Italic, nativeDefaults.RunStyle.Italic),
                GetNativeEmptyParagraphMarkFontFamilies(paragraph, runs).Concat(EnumerateNativeStyleFontFamilies(
                    markStyle, styleDefaults, tableRunStyleDefaults, nativeDefaults,
                    nativeFontMap?.UsePdfDefaultForDocumentDefaultFont != true)).ToArray(),
                IsNativeComplexScriptRun(paragraph, markProperties));
        }

        /// <summary>
        /// The least single line height among the fonts that draw a run, as a multiple of its size. A line of Arabic or Hebrew letters that
        /// the run's own font lacks is only as tall as the font that stands in for it.
        /// </summary>
        private static double ResolveNativeRunSingleLineHeight(WordParagraph run, NativeDocumentDefaults nativeDefaults,
            NativeParagraphStyleDefaults styleDefaults, NativeTableRunStyleDefaults tableRunStyleDefaults, NativeFontMap? nativeFontMap) {
            NativeCharacterStyleDefaults characterStyle =
                GetNativeCharacterStyleDefaults(run._document, GetNativeRunProperties(run));
            bool bold = ResolveNativeToggle(ReadNativeOnOff(GetNativeRunProperties(run).WChild("b")), characterStyle.Bold, styleDefaults.Bold, tableRunStyleDefaults.Bold, nativeDefaults.RunStyle.Bold);
            bool italic = ResolveNativeToggle(ReadNativeOnOff(GetNativeRunProperties(run).WChild("i")), characterStyle.Italic, styleDefaults.Italic, tableRunStyleDefaults.Italic, nativeDefaults.RunStyle.Italic);
            double own = ResolveNativeWordSingleLineHeight(
                nativeFontMap,
                bold,
                italic,
                EnumerateNativeParagraphOwnFontFamilies(run).Concat(EnumerateNativeStyleFontFamilies(
                    characterStyle, styleDefaults, tableRunStyleDefaults, nativeDefaults,
                    nativeFontMap?.UsePdfDefaultForDocumentDefaultFont != true)).ToArray(),
                IsNativeComplexScriptRun(run, GetNativeRunProperties(run)));
            if (nativeFontMap == null || run.Text?.Any(character => IsNativeRightToLeftLetter(character)) != true) return own;
            string? family = ResolveNativeTextRunFontFamily(run, characterStyle, styleDefaults, tableRunStyleDefaults, nativeDefaults, nativeFontMap);
            PdfCore.PdfStandardFont? slot = family == null
                ? ResolveNativeTextRunFont(run, characterStyle, styleDefaults, tableRunStyleDefaults, nativeDefaults, nativeFontMap) : null;
            return nativeFontMap.GetRightToLeftSubstitute(family, slot, bold, italic) is { } substitute &&
                run.Text.Any(character => IsNativeRightToLeftLetter(character) && substitute.Own.MapGlyph(character) == 0)
                ? Math.Min(own, ResolveNativeWordSingleLineHeight(nativeFontMap, bold, italic, new[] { GetNativeRightToLeftSubstitute(substitute.Own) })) : own;
        }

        private static double ResolveNativeLineSpacingHeight(double lineSpacingPoints, string? lineSpacingRule, double fontSize, double naturalLineHeight) {
            double requestedLineHeight = lineSpacingPoints / fontSize;
            if (lineSpacingRule == "atLeast") {
                return Math.Max(naturalLineHeight, requestedLineHeight);
            }

            return requestedLineHeight;
        }

        private static PdfCore.PdfTabLeaderStyle MapNativeTabLeader(string leader) {
            if (leader == "dot" || leader == "middleDot" || leader == "heavy") {
                return PdfCore.PdfTabLeaderStyle.Dots;
            }

            if (leader == "hyphen") {
                return PdfCore.PdfTabLeaderStyle.Hyphens;
            }

            if (leader == "underscore") {
                return PdfCore.PdfTabLeaderStyle.Underscores;
            }

            return PdfCore.PdfTabLeaderStyle.None;
        }

        private static PdfCore.PdfTabLeaderStyle MapNativeTabLeader(WordTabLeader leader) =>
            MapNativeTabLeader(leader.ToOpenXmlToken());

        private static PdfCore.PdfTabAlignment MapNativeTabAlignment(string alignment) {
            if (alignment == "bar") {
                return PdfCore.PdfTabAlignment.Bar;
            }

            if (alignment == "center") {
                return PdfCore.PdfTabAlignment.Center;
            }

            if (alignment == "right") {
                return PdfCore.PdfTabAlignment.Right;
            }

            if (alignment == "decimal") {
                return PdfCore.PdfTabAlignment.DecimalSeparator;
            }

            return PdfCore.PdfTabAlignment.Left;
        }

        private static PdfCore.PdfTabAlignment MapNativeTabAlignment(WordTabAlignment alignment) =>
            MapNativeTabAlignment(alignment.ToOpenXmlToken());

        private static char? GetNativeDecimalTabSeparator(WordParagraph paragraph) {
            string? symbol = paragraph._document.Settings.DecimalSymbol;
            return symbol is { Length: 1 } && !char.IsControl(symbol[0]) && !char.IsSurrogate(symbol[0]) ? symbol[0] : null;
        }

        private static global::OfficeIMO.OfficeAlignment MapNativeParagraphAlign(string? alignment, bool allowJustify = true) {
            if (alignment == "center") {
                return global::OfficeIMO.OfficeAlignment.Center;
            }

            if (alignment == "right") {
                return global::OfficeIMO.OfficeAlignment.Right;
            }

            if (allowJustify &&
                (alignment == "both" ||
                 alignment == "distribute" ||
                 alignment == "highKashida" ||
                 alignment == "lowKashida" ||
                 alignment == "mediumKashida" ||
                 alignment == "thaiDistribute")) {
                return global::OfficeIMO.OfficeAlignment.Justify;
            }

            return global::OfficeIMO.OfficeAlignment.Left;
        }

        private static string? ResolveNativeParagraphJustification(WordParagraph paragraph) =>
            ResolveNativeVisualJustification(NativeJustificationToken(paragraph.Justification) ?? GetNativeNumberingLevelJustification(paragraph) ??
                GetNativeParagraphStyleDefaults(paragraph).Alignment, IsNativeBiDiParagraph(paragraph));

        /// <summary>The justification of a numbering level goes before that of the style when the paragraph itself is numbered.</summary>
        private static string? GetNativeNumberingLevelJustification(WordParagraph paragraph) =>
            paragraph.Node().WChild("pPr").WChild("numPr").WChild("numId").Exists
                ? WordDocumentTraversal.GetListInfo(paragraph)?.ParagraphJustification : null;

        /// <summary>
        /// Word reads start and end, and also left and right, as the logical sides of the paragraph: a
        /// right-to-left paragraph starts at the right. Returns the physical side; justification is unchanged.
        /// </summary>
        private static string? ResolveNativeVisualJustification(string? alignment, bool rightToLeft) {
            if (alignment == null) return rightToLeft ? "right" : null;
            if (alignment == "start" || alignment == "left")
                return rightToLeft ? "right" : "left";
            if (alignment == "end" || alignment == "right")
                return rightToLeft ? "left" : "right";
            return alignment;
        }

        private static global::OfficeIMO.OfficeAlignment ResolveNativeParagraphAlign(WordParagraph paragraph, bool allowJustify = true) =>
            ResolveNativeHorizontalLineAlign(paragraph) is { } line ? line : allowJustify ? MapNativeParagraphAlign(ResolveNativeParagraphJustification(paragraph))
                : MapNativeParagraphAlign(ResolveNativeUnjustifiedJustification(paragraph), allowJustify: false);

        /// <summary>A horizontal line that is a picture carries its own alignment, which the paragraph's does not change.</summary>
        private static global::OfficeIMO.OfficeAlignment? ResolveNativeHorizontalLineAlign(WordParagraph paragraph) {
            const string office = "urn:schemas-microsoft-com:office:office";
            foreach (OfficeXmlNode run in paragraph.Node().WElements("r")) {
                OfficeXmlNode shape = run.WChild("pict").Child(WordXml.V, "shape");
                if (shape.IsNone || shape.Child(WordXml.V, "imagedata").IsNone || ParseNativeVmlBoolean(shape.Attr(office, "hr")) != true ||
                    IsNativeHiddenRunContent(paragraph._document, run)) continue;
                return shape.Attr(office, "hralign") switch {
                    "center" => global::OfficeIMO.OfficeAlignment.Center,
                    "right" => global::OfficeIMO.OfficeAlignment.Right,
                    "left" => global::OfficeIMO.OfficeAlignment.Left,
                    _ => null
                };
            }
            return null;
        }

        /// <summary>
        /// The physical side for a route that sets lines without justification: justified text keeps to the
        /// paragraph's starting side, which is the right in a right-to-left paragraph.
        /// </summary>
        private static string? ResolveNativeUnjustifiedJustification(WordParagraph paragraph) =>
            ResolveNativeUnjustifiedJustification(ResolveNativeParagraphJustification(paragraph), IsNativeBiDiParagraph(paragraph));

        private static string? ResolveNativeUnjustifiedJustification(string? alignment, bool rightToLeft) =>
            MapNativeParagraphAlign(alignment) == global::OfficeIMO.OfficeAlignment.Justify
                ? rightToLeft ? "right" : "left"
                : alignment;

        private static bool IsNativeBiDiParagraph(WordParagraph paragraph) =>
            (ReadNativeDirectParagraphOnOff(paragraph, "bidi") ?? GetNativeParagraphStyleDefaults(paragraph).BiDi) == true;

        private static global::OfficeIMO.OfficeAlignment ResolveNativeColumnAlign(WordParagraph paragraph) =>
            ResolveNativeDisplayMathAlign(paragraph) ?? MapNativeColumnAlign(ResolveNativeUnjustifiedJustification(paragraph));

        private static global::OfficeIMO.OfficeAlignment MapNativeColumnAlign(string? alignment) {
            if (alignment == "center") {
                return global::OfficeIMO.OfficeAlignment.Center;
            }

            if (alignment == "right") {
                return global::OfficeIMO.OfficeAlignment.Right;
            }

            return global::OfficeIMO.OfficeAlignment.Left;
        }

        private static global::OfficeIMO.OfficeTextVerticalAlignment MapNativeCellVerticalAlign(string? alignment) =>
            MapNativeNullableCellVerticalAlign(alignment) ?? global::OfficeIMO.OfficeTextVerticalAlignment.Top;

        private static global::OfficeIMO.OfficeTextVerticalAlignment? MapNativeNullableCellVerticalAlign(string? alignment) {
            if (alignment == null) {
                return null;
            }

            if (alignment == "center") {
                return global::OfficeIMO.OfficeTextVerticalAlignment.Center;
            }

            if (alignment == "bottom") {
                return global::OfficeIMO.OfficeTextVerticalAlignment.Bottom;
            }

            return global::OfficeIMO.OfficeTextVerticalAlignment.Top;
        }

        private static global::OfficeIMO.OfficeTextVerticalAlignment? MapNativeNullableCellVerticalAlign(OfficeTextVerticalAlignment? alignment) =>
            MapNativeNullableCellVerticalAlign(NativeCellVerticalAlignmentToken(alignment));

        private static int GetHeadingLevel(WordParagraph paragraph) {
            return GetNativeTableOfContentsHeadingLevel(paragraph);
        }

        private static global::OfficeIMO.OfficeColor? GetNativeHeadingColor(int headingLevel, global::OfficeIMO.OfficeColor? explicitColor) {
            if (explicitColor.HasValue || headingLevel <= 0) {
                return explicitColor;
            }

            // Imported headings with no source color use ordinary automatic text color.
            // Declared run, style and document-default colors remain owned by run resolution.
            return global::OfficeIMO.OfficeColor.Black;
        }


        private static (double Header, double Footer) GetNativeHeaderFooterMarginExpansion(WordSection section, WordPdfExportOptions? options) {
            Dictionary<WordParagraph, (int Level, string Marker)> listMarkers =
                WordDocumentTraversal.BuildListMarkers(section._document);
            return GetNativeHeaderFooterMarginExpansion(section, options, listMarkers);
        }

        private static (double Header, double Footer) GetNativeHeaderFooterMarginExpansion(
            WordSection section,
            WordPdfExportOptions? options,
            IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers) {
            if (options?.EffectiveMargins != null) {
                return (0D, 0D);
            }

            double headerExpansion = UsesNativeRunningHeader(section, options) ? 0D : GetNativeHeaderFooterMarginExpansion(
                listMarkers,
                section.ResolveDefaultHeader(),
                section.PageSetup.DifferentFirstPage ? section.ResolveFirstHeader() : null,
                section.PageSetup.DifferentOddAndEvenPages ? section.ResolveEvenHeader() : null);
            double footerExpansion = UsesNativeRunningFooter(section, options) ? 0D : GetNativeFooterMarginExpansion(
                listMarkers,
                section.ResolveDefaultFooter(),
                section.PageSetup.DifferentFirstPage ? section.ResolveFirstFooter() : null,
                section.PageSetup.DifferentOddAndEvenPages ? section.ResolveEvenFooter() : null);

            double signedTop = section.PageSetup.Margins.Top.GetValueOrDefault().ToPoints();
            double signedBottom = section.PageSetup.Margins.Bottom.GetValueOrDefault().ToPoints();
            // A negative margin fixes the body edge, so the running story never pushes it.
            if (signedTop < 0D) headerExpansion = 0D;
            if (signedBottom < 0D) footerExpansion = 0D;
            double baseTop = Math.Abs(signedTop);
            if (section._document.Settings.GutterAtTop) baseTop += Math.Abs(section.PageSetup.Margins.Gutter.GetValueOrDefault().ToPoints());
            double baseBottom = Math.Abs(signedBottom);
            double availableBodyHeight = Math.Max(0D, GetNativePageSize(section, options).Height.ToPoints() - baseTop - baseBottom);
            double minimumBodyHeight = Math.Min(NativeMinimumBodyHeight, availableBodyHeight);
            double maximumExpansion = Math.Max(0D, availableBodyHeight - minimumBodyHeight);
            double totalExpansion = headerExpansion + footerExpansion;
            if (totalExpansion > maximumExpansion && totalExpansion > 0D) {
                headerExpansion = maximumExpansion * (headerExpansion / totalExpansion);
                footerExpansion = maximumExpansion - headerExpansion;
            }

            return (headerExpansion, footerExpansion);
        }

        private static double GetNativeHeaderFooterMarginExpansion(IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, params WordHeaderFooter?[] variants) {
            int maxLines = 0;
            foreach (WordHeaderFooter? variant in variants) {
                maxLines = Math.Max(maxLines, GetNativeHeaderFooterLineCount(variant, listMarkers));
            }

            return GetNativeHeaderFooterMarginExpansion(maxLines, GetNativeHeaderFooterLineHeight(variants));
        }

        private static double GetNativeFooterMarginExpansion(IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, params WordHeaderFooter?[] variants) {
            int maxLines = 0;
            foreach (WordHeaderFooter? variant in variants) {
                maxLines = Math.Max(maxLines, GetNativeHeaderFooterLineCount(variant, listMarkers));
            }

            return GetNativeFooterMarginExpansion(maxLines, GetNativeHeaderFooterLineHeight(variants));
        }

        private static double GetNativeHeaderFooterTextMarginExpansion(params NativeHeaderFooterText?[] variants) {
            int maxLines = 0;
            foreach (NativeHeaderFooterText? variant in variants) {
                maxLines = Math.Max(maxLines, GetNativeHeaderFooterTextLineCount(variant));
            }

            return GetNativeHeaderFooterMarginExpansion(maxLines);
        }

        private static double GetNativeHeaderFooterMarginExpansion(int maxLines, double lineHeight = NativeHeaderFooterLineHeight) {
            if (maxLines <= 2) {
                return 0D;
            }

            return (maxLines - 2) * lineHeight + NativeHeaderFooterBodyGap;
        }

        private static double GetNativeFooterMarginExpansion(int maxLines, double lineHeight = NativeHeaderFooterLineHeight) {
            if (maxLines <= 1) {
                return 0D;
            }

            return ((maxLines - 1) * lineHeight) + NativeHeaderFooterBodyGap;
        }

        private static double GetNativeHeaderFooterLineHeight(params WordHeaderFooter?[] variants) {
            double maxFontSize = NativeHeaderFooterFontSize;
            foreach (WordHeaderFooter? variant in variants) {
                foreach (double fontSize in EnumerateNativeHeaderFooterFontSizes(variant)) {
                    if (fontSize > maxFontSize) {
                        maxFontSize = fontSize;
                    }
                }
            }

            return maxFontSize * 1.2D;
        }

        private static int GetNativeHeaderFooterLineCount(WordHeaderFooter? headerFooter, IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers) {
            if (headerFooter == null) {
                return 0;
            }

            // Some Word files carry several whitespace-only header paragraphs.
            // They paint nothing and Word does not move the body down for them.
            // Keep the existing line estimate when any visible header content exists.
            bool whitespaceOnly = true;
            foreach (WordElement element in headerFooter.Elements) {
                if (element is not WordParagraph paragraph ||
                    !string.IsNullOrWhiteSpace(GetNativeHeaderFooterParagraphText(paragraph, listMarkers, out _)) ||
                    paragraph.EnumerateImages().Any() || paragraph.PictureControl?.Image != null ||
                    paragraph.NativeShape() != null || GetNativeChart(paragraph) != null || paragraph.NativeTextBox() != null) {
                    whitespaceOnly = false;
                    break;
                }
            }
            if (whitespaceOnly) {
                return 0;
            }

            int textLines = GetNativeHeaderFooterTextLineCount(GetNativeHeaderFooterText(headerFooter, listMarkers));
            int structuralLines = 0;
            foreach (WordElement element in CollapseNativeParagraphElements(headerFooter.Elements)) {
                structuralLines += GetNativeHeaderFooterElementLineCount(element, listMarkers);
            }

            return Math.Max(textLines, structuralLines);
        }

        private static int GetNativeHeaderFooterElementLineCount(WordElement element, IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers) {
            return element switch {
                WordParagraph paragraph => GetNativeHeaderFooterParagraphLineCount(paragraph, listMarkers),
                WordTable table => GetNativeHeaderFooterTableLineCount(table, listMarkers),
                WordHyperlink link when !string.IsNullOrWhiteSpace(link.Text) => 1,
                _ => 0
            };
        }

        private static int GetNativeHeaderFooterTableLineCount(WordTable table, IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers) {
            int lineCount = 0;
            foreach (WordTableRow row in GetNativeVisibleTableRows(table)) {
                int rowLineCount = 0;
                foreach (WordTableCell cell in row.Cells) {
                    int cellLineCount = 0;
                    foreach (WordParagraph paragraph in GetNativeCellParagraphs(cell)) {
                        cellLineCount += GetNativeHeaderFooterParagraphLineCount(paragraph, listMarkers);
                    }

                    rowLineCount = Math.Max(rowLineCount, cellLineCount);
                }

                lineCount += rowLineCount;
            }

            return lineCount;
        }

        private static int GetNativeHeaderFooterParagraphLineCount(WordParagraph paragraph, IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers) {
            string? text = GetNativeHeaderFooterParagraphText(paragraph, listMarkers, out _);
            return Math.Max(1, CountNativeHeaderFooterLines(text));
        }

        private static int GetNativeHeaderFooterTextLineCount(NativeHeaderFooterText? text) {
            if (text == null) {
                return 0;
            }

            return Math.Max(
                CountNativeHeaderFooterLines(text.Left),
                Math.Max(
                    CountNativeHeaderFooterLines(text.Center),
                    CountNativeHeaderFooterLines(text.Right)));
        }

        private static int CountNativeHeaderFooterLines(string? text) {
            if (string.IsNullOrEmpty(text)) {
                return 0;
            }

            string normalized = text!.Replace("\r\n", "\n").Replace('\r', '\n');
            int lines = 1;
            for (int index = 0; index < normalized.Length; index++) {
                if (normalized[index] == '\n') {
                    lines++;
                }
            }

            return lines;
        }

        private static string GetNativePageNumberFormat(WordPdfExportOptions? options) {
            string? format = options?.PageNumberFormat;
            if (string.IsNullOrWhiteSpace(format)) {
                return "{page}/{pages}";
            }

            return format!.Replace("{current}", "{page}").Replace("{total}", "{pages}");
        }

        private static string? BuildNativeKeywords(WordPdfExportOptions? options, OfficeDocumentProperties properties) {
            return options?.PdfOptions.Properties.Keywords ?? properties.Keywords;
        }

        private static global::OfficeIMO.OfficeColor? ParseNativeColor(string? hex) {
            if (hex == null || string.IsNullOrWhiteSpace(hex) || hex.Equals("auto", StringComparison.OrdinalIgnoreCase)) {
                return null;
            }

            string value = hex.Trim();
            int metadataSeparator = value.IndexOf(' ');
            if (metadataSeparator > 0) {
                value = value.Substring(0, metadataSeparator);
            }

            if (value.Equals("none", StringComparison.OrdinalIgnoreCase) ||
                !OfficeColor.TryParse(value, out OfficeColor color)) {
                return null;
            }

            return color;
        }

        private static global::OfficeIMO.OfficeColor? MapNativeHighlight(string? highlight) =>
            ParseNativeColor(WordConverterNodes.HighlightColorHexOfToken(highlight));

        /// <summary>The <c>w:jc</c> token of a paragraph alignment, or null.</summary>
        private static string? NativeJustificationToken(WordParagraphAlignment? alignment) => alignment switch {
            null => null,
            WordParagraphAlignment.Left => "left",
            WordParagraphAlignment.Start => "start",
            WordParagraphAlignment.Center => "center",
            WordParagraphAlignment.Right => "right",
            WordParagraphAlignment.End => "end",
            WordParagraphAlignment.Both => "both",
            WordParagraphAlignment.MediumKashida => "mediumKashida",
            WordParagraphAlignment.Distribute => "distribute",
            WordParagraphAlignment.NumTab => "numTab",
            WordParagraphAlignment.HighKashida => "highKashida",
            WordParagraphAlignment.LowKashida => "lowKashida",
            WordParagraphAlignment.ThaiDistribute => "thaiDistribute",
            _ => throw new ArgumentOutOfRangeException(nameof(alignment), alignment, "Unsupported paragraph alignment.")
        };

        /// <summary>The <c>w:vAlign</c> token of a cell vertical alignment, or null.</summary>
        private static string? NativeCellVerticalAlignmentToken(OfficeTextVerticalAlignment? alignment) => alignment switch {
            null => null,
            OfficeTextVerticalAlignment.Top => "top",
            OfficeTextVerticalAlignment.Center => "center",
            OfficeTextVerticalAlignment.Bottom => "bottom",
            _ => throw new ArgumentOutOfRangeException(nameof(alignment), alignment, "Unsupported cell vertical alignment.")
        };

    }
}
