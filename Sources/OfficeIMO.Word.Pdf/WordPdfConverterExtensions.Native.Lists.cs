using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static bool TryRenderNativeList(
            INativePdfFlow pdf,
            IReadOnlyList<WordElement> elements,
            ref int index,
            Dictionary<WordParagraph, (int Level, string Marker)> listMarkers,
            Dictionary<WordParagraph, (int Level, int Index)> listIndices,
            NativeNoteNumbering footnoteNumbersById,
            NativeDocumentDefaults nativeDefaults,
            NativeFontMap nativeFontMap,
            IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations) {
            if (elements[index] is not WordParagraph firstParagraph ||
                !TryGetNativeListItem(firstParagraph, listMarkers, listIndices, footnoteNumbersById, nativeDefaults, nativeFontMap, headingDestinations, out bool ordered, out int level, out int startNumber, out PdfCore.PdfListItem? item, out global::OfficeIMO.OfficeAlignment align, out global::OfficeIMO.OfficeColor? color, out PdfCore.PdfListStyle? style)) {
                return false;
            }

            var items = new List<PdfCore.PdfListItem> { item! };
            var paragraphs = new List<WordParagraph> { firstParagraph };
            int nextIndex = index + 1;
            int expectedNumber = startNumber + 1;
            // A Word keep-lines constraint applies to one numbered paragraph, not the whole list.
            while (style?.KeepTogether != true && nextIndex < elements.Count &&
                   elements[nextIndex] is WordParagraph paragraph &&
                   TryGetNativeListItem(paragraph, listMarkers, listIndices, footnoteNumbersById, nativeDefaults, nativeFontMap, headingDestinations, out bool nextOrdered, out int nextLevel, out int nextNumber, out PdfCore.PdfListItem? nextItem, out global::OfficeIMO.OfficeAlignment nextAlign, out global::OfficeIMO.OfficeColor? nextColor, out PdfCore.PdfListStyle? nextStyle) &&
                   nextOrdered == ordered &&
                   nextLevel == level &&
                   nextAlign == align &&
                   nextColor.Equals(color) &&
                   NativeListStylesEquivalent(nextStyle, style) &&
                   NativeListContextualSpacingEquivalent(firstParagraph, paragraph) &&
                   (!ordered || nextNumber == expectedNumber)) {
                items.Add(nextItem!);
                paragraphs.Add(paragraph);
                nextIndex++;
                expectedNumber++;
            }

            style = ApplyNativeListContextualItemSpacing(style, paragraphs);
            bool suppressBefore = ShouldSuppressNativeContextualSpacingBefore(firstParagraph);
            bool suppressAfter = ShouldSuppressNativeContextualSpacingAfter(paragraphs[paragraphs.Count - 1],
                nextIndex < elements.Count ? elements[nextIndex] as WordParagraph : null);
            double? declaredSpacingAfter = ((style?.SpacingAfter)?.ToPoints());
            if (style != null && (suppressBefore || suppressAfter)) {
                style = style.Clone();
                if (suppressBefore) style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
                if (suppressAfter) style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D);
            }
            if (style != null && RenderNativeDocumentStartSpacing(pdf, firstParagraph, style.SpacingBefore.GetValueOrDefault().ToPoints())) {
                style = style.Clone();
                style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
            }
            if (ordered) {
                pdf.RichNumbered(items, align, color, startNumber, style);
            } else {
                pdf.RichBullets(items, align, color, style);
            }
            if (suppressAfter && pdf is NativeSpacingCollapseFlow collapseFlow)
                collapseFlow.RetainSuppressedSpacingAfter(declaredSpacingAfter);

            index = nextIndex - 1;
            return true;
        }

        private static bool TryGetNativeListItem(
            WordParagraph paragraph,
            Dictionary<WordParagraph, (int Level, string Marker)> listMarkers,
            Dictionary<WordParagraph, (int Level, int Index)> listIndices,
            NativeNoteNumbering footnoteNumbersById,
            NativeDocumentDefaults nativeDefaults,
            NativeFontMap nativeFontMap,
            IReadOnlyDictionary<OfficeXmlNode, string> headingDestinations,
            out bool ordered,
            out int level,
            out int index,
            out PdfCore.PdfListItem? item,
            out global::OfficeIMO.OfficeAlignment align,
            out global::OfficeIMO.OfficeColor? color,
            out PdfCore.PdfListStyle? style) {
            ordered = false;
            level = 0;
            index = 1;
            item = null;
            align = global::OfficeIMO.OfficeAlignment.Left;
            color = null;
            style = null;

            if (!listMarkers.TryGetValue(paragraph, out var marker) ||
                !listIndices.TryGetValue(paragraph, out var listIndex)) {
                return false;
            }

            WordDocumentTraversal.ListInfo? info = WordDocumentTraversal.GetListInfo(paragraph);
            if (info == null || !info.Value.MarkerVisible || marker.Level != info.Value.Level || listIndex.Level != info.Value.Level) {
                return false;
            }

            // List blocks write their markers as text.
            if (info.Value.PictureBulletId.HasValue) return false;

            // Space and nothing suffixes follow each item's actual marker advance.
            // The paragraph path retains that per-item position instead of a shared column.
            if (info.Value.LevelSuffix is WordListLevelSuffix.Space or WordListLevelSuffix.Nothing) return false;
            // A level with empty text numbers nothing, where a list block would fall back to its own marker.
            if (string.IsNullOrEmpty(marker.Marker)) return false;
            // A list block cannot rule its label and the tab after it.
            if (GetNativeListMarkerRevision(paragraph) != null) return false;
            // A list block keeps its markers at the left.
            if (IsNativeBiDiParagraph(paragraph)) return false;
            // List blocks have no paragraph fill or borders; such items use the panel-backed paragraph path.
            NativeParagraphBorders borders = GetNativeEffectiveParagraphBorders(paragraph);
            if (ParseNativeColor(GetNativeEffectiveParagraphShadingFill(paragraph)).HasValue || HasNativeParagraphBorder(borders) ||
                GetNativeUndrawnBorderSpace(paragraph, borders.Top, next: false) > 0D ||
                GetNativeUndrawnBorderSpace(paragraph, borders.Bottom, next: true) > 0D) return false;

            // A list block spans its frame; an item that stops short of the right margin is laid out as a paragraph.
            if (Math.Abs(paragraph.IndentEnd?.ToPoints() ?? GetNativeParagraphStyleDefaults(paragraph).RightIndent ??
                GetNativeDefaultParagraphIndentation(paragraph._document).Right ?? 0D) > 0.01D) return false;

            // Numbering tabs may place the first line before or after the
            // continuation indent. Paragraphs preserve both positions;
            // list blocks expose one shared text column.
            if (HasNativeParagraphBarTabs(paragraph) || PrefersNativeCustomNumberingTabs(paragraph) ||
                HasNativeIndependentListTabAdvance(paragraph, marker.Marker, nativeDefaults, nativeFontMap)) return false;

            // The inline paragraph path carries marker run typography. List blocks
            // expose a uniform marker font but do not carry width or tracking.
            NativeResolvedTextStyle paragraphTextStyle = ResolveNativeTextRunStyle(paragraph,
                nativeDefaults: nativeDefaults, nativeFontMap: nativeFontMap);
            NativeTextSpacing markerSpacing = ResolveNativeListMarkerTextSpacing(info.Value, paragraphTextStyle.ListMarkerTextSpacing);
            if (HasNativeTextSpacing(paragraphTextStyle.TextSpacing) ||
                markerSpacing.WidthPercentage != 100D || markerSpacing.CharacterSpacing != 0D) return false;

            // A differently sized or styled label changes only the first line's
            // metrics. Paragraph runs retain that boundary across wrapped lines.
            NativeResolvedTextStyle markerTextStyle = ResolveNativeListMarkerTextStyle(paragraph, default, nativeDefaults, nativeFontMap);
            if (!DoubleEquals(info.Value.MarkerFontSize ?? markerTextStyle.EffectiveFontSize,
                    paragraphTextStyle.EffectiveFontSize) ||
                ResolveNativeListMarkerFont(info.Value, marker.Marker, markerTextStyle, nativeFontMap) != paragraphTextStyle.Font ||
                !string.Equals(ResolveNativeListMarkerFontFamily(info.Value, marker.Marker, markerTextStyle, nativeFontMap),
                    paragraphTextStyle.FontFamily, StringComparison.OrdinalIgnoreCase) ||
                (info.Value.MarkerBold ?? markerTextStyle.Bold) != paragraphTextStyle.Bold ||
                (info.Value.MarkerItalic ?? markerTextStyle.Italic) != paragraphTextStyle.Italic ||
                HasNativeSmallCapsListMarker(marker.Marker, info.Value, markerTextStyle) ||
                // A list block strikes its text but not its marker.
                (info.Value.MarkerStrike ?? markerTextStyle.Strike) || paragraphTextStyle.Strike ||
                (MapNativeUnderlineStyle(info.Value.MarkerUnderline) ?? OfficeTextDecorationStyle.None) != OfficeTextDecorationStyle.None ||
                ResolveNativeListMarkerFontStrut(info.Value, marker.Marker, markerTextStyle.FontFamily, markerTextStyle.Font,
                    nativeFontMap) != null) return false;

            if (HasNativePageBreakBefore(paragraph) ||
                paragraph.IsPageBreak ||
                paragraph.NativeShape() != null ||
                paragraph.NativeTextBox() != null ||
                GetNativeChart(paragraph) != null ||
                paragraph.PictureControl?.Image != null ||
                GetNativePictureControls(paragraph).Any(sdtRun => IsNativePictureControlWithImage(paragraph, sdtRun)) ||
                paragraph.Image != null) {
                return false;
            }

            List<WordParagraph> runs = GetNativeRuns(paragraph);
            if (runs.Any(run => !IsNativeHiddenTextRun(run, paragraph) &&
                run.GetNonTextBreakPositions()?.Values.Any(type => type == WordBreakType.Page || type == WordBreakType.Column) == true)) return false;
            if (runs.Any(run => run.IsImage || run.IsSmartArt || run.NativeShapes().Any() || EnumerateNativeCharts(run).Any() || run.NativeTextBoxes().Any()) ||
                HasNativeParagraphShapeGroups(runs)) {
                return false;
            }

            List<PdfCore.PdfTextRun> richRuns = CreateNativeCellParagraphRuns(paragraph, footnoteNumbersById, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap);
            string content = string.Concat(richRuns.Select(run => run.Text));
            if (string.IsNullOrWhiteSpace(content)) {
                return false;
            }

            // List blocks have no tab stops of their own; text with tabs is laid out as a paragraph.
            if (content.IndexOf('\t') >= 0) return false;

            // Its marker starts inside the text area too. One that hangs out of it is laid out as a paragraph.
            (double textIndent, double firstLineIndent) = ResolveNativeListIndentation(paragraph, GetNativeParagraphStyleDefaults(paragraph), info.Value);
            if (textIndent + Math.Min(0D, firstLineIndent) < 0D) return false;

            bool itemOrdered = info.Value.Ordered;
            string displayMarker = itemOrdered
                ? marker.Marker
                : NormalizeNativeBulletMarker(marker.Marker);
            displayMarker = ApplyNativeListMarkerCase(displayMarker, info.Value, markerTextStyle);
            ordered = itemOrdered;
            level = info.Value.Level;
            index = listIndex.Index;
            string[] bookmarks = GetNativeParagraphBookmarkNames(paragraph).ToArray();
            string? destination = bookmarks.FirstOrDefault();
            if (string.IsNullOrEmpty(destination)) headingDestinations.TryGetValue(paragraph.Node(), out destination);
            item = new PdfCore.PdfListItem(richRuns, destination, string.IsNullOrWhiteSpace(displayMarker) ? null : displayMarker) {
                BookmarkAliases = bookmarks.Skip(1).ToArray()
            };
            align = ResolveNativeParagraphAlign(paragraph);
            color = paragraphTextStyle.MarkerColor;
            style = CreateNativeListStyle(paragraph, info.Value, displayMarker, nativeDefaults, markerTextStyle, nativeFontMap);
            PdfCore.PdfTextRun measuredMarker = CreateNativeListMarkerTextRun(displayMarker, paragraph,
                markerTextStyle, nativeFontMap, includeSuffix: false);
            double markerWidth = nativeFontMap.MeasureText(measuredMarker)
                ?? EstimateNativeListMarkerWidth(displayMarker, (measuredMarker.FontSize?.ToPoints()) ?? nativeDefaults.FontSize);
            // An overrun advances only the first line to the next Word tab stop.
            // The paragraph path keeps continuation lines at the authored indent.
            if (markerWidth - GetNativeMarkerAnchorShift(info.Value, markerWidth) > (style.MarkerWidth?.ToPoints()) + 0.01D)
                return false;
            return true;
        }

        private static string NormalizeNativeBulletMarker(string marker) {
            if (string.IsNullOrWhiteSpace(marker)) {
                return "•";
            }

            return marker.Trim() switch {
                "\uf0b7" => "•",
                "\u00b7" => "•",
                "\u25cf" => "•",
                "\u006f" => "o",
                _ => marker
            };
        }

        private static PdfCore.PdfListStyle CreateNativeListStyle(WordParagraph paragraph, WordDocumentTraversal.ListInfo info, string marker, NativeDocumentDefaults nativeDefaults, NativeResolvedTextStyle markerTextStyle, NativeFontMap nativeFontMap) {
            NativeParagraphStyleDefaults styleDefaults = GetNativeParagraphStyleDefaults(paragraph);
            (double textIndent, double firstLineIndent) = ResolveNativeListIndentation(paragraph, styleDefaults, info);
            double markerIndent = Math.Max(0D, textIndent + Math.Min(0D, firstLineIndent));
            double fontSize = ResolveNativeParagraphEffectiveFontSize(paragraph, nativeDefaults, styleDefaults);
            double naturalLineHeight = ResolveNativeParagraphSingleLineHeight(paragraph, nativeDefaults, styleDefaults, nativeFontMap: nativeFontMap);
            NativeLineSpacing lineSpacing = ResolveNativeParagraphLineSpacing(paragraph, styleDefaults, nativeDefaults);
            double lineHeight = lineSpacing.Resolve(fontSize, naturalLineHeight) ?? nativeDefaults.ParagraphLineHeight;
            double markerFontSize = info.MarkerFontSize ?? fontSize;

            var style = new PdfCore.PdfListStyle {
                IndentStart = global::OfficeIMO.OfficeLength.Points(markerIndent),
                MarkerAlignsAtIndent = true,
                MarkerFeatureSettings = default(NativeTextSpacing).ResolveFeatureSettings(markerFontSize),
                MarkerGap = global::OfficeIMO.OfficeLength.Points(0D),
                MarkerWidth = global::OfficeIMO.OfficeLength.Points(Math.Max(0D, textIndent - markerIndent)),
                MarkerFont = ResolveNativeListMarkerFont(info, marker, markerTextStyle, nativeFontMap),
                MarkerFontFamily = ResolveNativeListMarkerFontFamily(info, marker, markerTextStyle, nativeFontMap),
                MarkerFontSize = global::OfficeIMO.OfficeLength.Points(info.MarkerFontSize ?? ResolveNativeParagraphFontSize(paragraph, nativeDefaults, styleDefaults)),
                // A Word marker inherits the source text colour when its numbering level leaves it unset.
                // Make that resolved colour explicit so PDF authoring-theme defaults do not replace it.
                MarkerColor = ParseNativeColor(info.MarkerColorHex) ?? markerTextStyle.MarkerColor ?? global::OfficeIMO.OfficeColor.Black,
                MarkerAlignment = MapNativeListMarkerAlign(info.Alignment) ?? global::OfficeIMO.OfficeAlignment.Left,
                MarkerBold = info.MarkerBold ?? markerTextStyle.Bold,
                MarkerItalic = info.MarkerItalic ?? markerTextStyle.Italic
            };

            style.LineHeight = lineHeight;
            style.LayoutLineSpacing = lineSpacing.ToPdfLineSpacing(naturalLineHeight);
            style.FontSize = global::OfficeIMO.OfficeLength.Points(ResolveNativeParagraphLayoutFontSize(paragraph, nativeDefaults, styleDefaults));

            PdfCore.PdfParagraphStyle paragraphStyle = CreateNativeParagraphStyle(paragraph, nativeDefaults, nativeFontMap);
            style.SpacingBefore = paragraphStyle.SpacingBefore;
            style.SpacingAfter = paragraphStyle.SpacingAfter;

            // Each item is a Word paragraph. Its before/after spacing collapses
            // to the larger gap even when several paragraphs share a PDF list.
            double itemBefore = style.SpacingBefore.GetValueOrDefault().ToPoints(), itemAfter = style.SpacingAfter?.ToPoints() ?? 0D;
            style.ItemSpacing = global::OfficeIMO.OfficeLength.Points(nativeDefaults.AddsParagraphSpacing ? itemBefore + itemAfter : Math.Max(itemBefore, itemAfter));

            style.KeepTogether = paragraph.Node().WChild("pPr").WChild("keepLines").OnOff() ?? styleDefaults.KeepTogether ?? false;
            style.KeepTogetherOverflow = UsesModernNativeWordLayout(paragraph._document)
                ? PdfCore.PdfKeepTogetherOverflowBehavior.SplitAcrossPages : PdfCore.PdfKeepTogetherOverflowBehavior.SplitAcrossFrames;
            style.KeepWithNext = paragraph.Node().WChild("pPr").WChild("keepNext").OnOff() ?? styleDefaults.KeepWithNext ?? false;
            style.WidowControl = ReadNativeDirectParagraphOnOff(paragraph, "widowControl") ?? styleDefaults.WidowControl ?? nativeDefaults.ParagraphWidowControl;
            style.SuppressLineNumbers = ReadNativeDirectParagraphOnOff(paragraph, "suppressLineNumbers") ?? styleDefaults.SuppressLineNumbers ?? false;
            ApplyNativeListJustification(style, paragraph);
            return style;
        }

        /// <summary>A list item justifies exactly as the same paragraph would outside the list.</summary>
        private static void ApplyNativeListJustification(PdfCore.PdfListStyle style, WordParagraph paragraph) {
            var justification = new PdfCore.PdfParagraphStyle();
            ApplyNativeParagraphJustification(justification, paragraph);
            style.JustificationMode = justification.JustificationMode;
            style.JustifyExplicitLineBreaks = justification.JustifyExplicitLineBreaks;
            style.JustifyLastLine = justification.JustifyLastLine;
            style.AlignJustifiedRemainderRight = justification.AlignJustifiedRemainderRight;
            style.UseWordJustificationSpacing = justification.UseWordJustificationSpacing;
            style.CompressJustifiedWordSpaces = justification.CompressJustifiedWordSpaces;
        }

        private static PdfCore.PdfListStyle? ApplyNativeListContextualItemSpacing(PdfCore.PdfListStyle? style, IReadOnlyList<WordParagraph> paragraphs) {
            if (style == null || paragraphs.Count < 2) {
                return style;
            }

            for (int i = 0; i < paragraphs.Count - 1; i++) {
                if (!ShouldSuppressNativeContextualSpacingAfter(paragraphs[i], paragraphs[i + 1])) {
                    return style;
                }
            }

            PdfCore.PdfListStyle contextualStyle = style.Clone();
            contextualStyle.ItemSpacing = global::OfficeIMO.OfficeLength.Points(0D);
            return contextualStyle;
        }

        private static bool NativeListContextualSpacingEquivalent(WordParagraph first, WordParagraph next) {
            bool contextual = UsesNativeContextualSpacing(first);
            return contextual == UsesNativeContextualSpacing(next) && (!contextual ||
                string.Equals(GetNativeParagraphStyleIdentity(first), GetNativeParagraphStyleIdentity(next), StringComparison.Ordinal));
        }

        /// <summary>
        /// Numbering replaces the indents of everything below the place that attaches it: numbering on the paragraph replaces
        /// the style's indents, and numbering on a style replaces only the indents that style inherits. An indent the
        /// numbering level leaves out still comes from the style.
        /// </summary>
        private static (double? Left, double? FirstLine) ResolveNativeListStyleIndent(
            WordParagraph paragraph, NativeParagraphStyleDefaults styleDefaults, WordDocumentTraversal.ListInfo info) {
            bool direct = paragraph.Node().WChild("pPr").WChild("numPr").Exists;
            return (
                (direct ? null : styleDefaults.ListLeftIndent) ?? (info.LeftIndentTwips.HasValue ? null : styleDefaults.LeftIndent),
                (direct ? null : styleDefaults.ListFirstLineIndent) ?? (info.HangingIndentTwips.HasValue || info.FirstLineIndentTwips.HasValue ? null : styleDefaults.FirstLineIndent));
        }

        /// <summary>
        /// Resolves the text indent and the first line's offset of a list item. A numbering level that declares no indent adds none.
        /// </summary>
        private static (double Left, double FirstLine) ResolveNativeListIndentation(
            WordParagraph paragraph, NativeParagraphStyleDefaults styleDefaults, WordDocumentTraversal.ListInfo info) {
            (double? Left, double? FirstLine) styleIndent = ResolveNativeListStyleIndent(paragraph, styleDefaults, info);
            (double? Left, double? _, double? FirstLine) defaults = GetNativeDefaultParagraphIndentation(paragraph._document);
            double left = paragraph.IndentStart?.ToPoints() ?? styleIndent.Left ??
                info.LeftIndentTwips / 20D ?? defaults.Left ?? 0D;
            double firstLine = -paragraph.HangingIndent?.ToPoints() ?? paragraph.FirstLineIndent?.ToPoints() ?? styleIndent.FirstLine ??
                -info.HangingIndentTwips / 20D ?? info.FirstLineIndentTwips / 20D ?? defaults.FirstLine ?? 0D;
            return (left, firstLine);
        }

        private static void ApplyNativeMarkerlessListIndent(WordParagraph paragraph, PdfCore.PdfParagraphStyle style) {
            WordDocumentTraversal.ListInfo? info = WordDocumentTraversal.GetListInfo(paragraph);
            if (info == null || info.Value.MarkerVisible) return;
            ApplyNativeInlineListIndent(paragraph, style);
        }

        private static void ApplyNativeInlineListIndent(WordParagraph paragraph, PdfCore.PdfParagraphStyle style) {
            WordDocumentTraversal.ListInfo? info = WordDocumentTraversal.GetListInfo(paragraph);
            if (info == null) return;

            (double left, double firstLine) = ResolveNativeListIndentation(paragraph, GetNativeParagraphStyleDefaults(paragraph), info.Value);
            style.IndentStart = global::OfficeIMO.OfficeLength.Points(left);
            style.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(firstLine);
            // Rebase against the resolved continuation frame, after numbering
            // indentation has replaced the paragraph style's provisional value.
            RefreshNativeParagraphTabStops(paragraph, style);
        }

        private static string ResolveNativeInlineListMarkerSuffix(WordListLevelSuffix? suffix) =>
            WordDocumentTraversal.ResolveTextListMarkerSuffix(suffix);

        private static double GetNativeMarkerAnchorShift(WordDocumentTraversal.ListInfo info, double width) =>
            info.Alignment switch {
                OfficeHorizontalAlignment.Right => width,
                OfficeHorizontalAlignment.Center => width / 2D,
                _ => 0D
            };

        private static void ApplyNativeInlineListMarkerAlignment(WordParagraph paragraph, string marker,
            PdfCore.PdfParagraphStyle style, NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
            WordDocumentTraversal.ListInfo? info = WordDocumentTraversal.GetListInfo(paragraph);
            if (info == null || marker.Length == 0) return;
            NativeResolvedTextStyle textStyle = ResolveNativeListMarkerTextStyle(paragraph, default, nativeDefaults, nativeFontMap);
            PdfCore.PdfTextRun markerRun = CreateNativeListMarkerTextRun(marker, paragraph, textStyle,
                nativeFontMap, includeSuffix: false);
            if (MeasureNativeListMarker(markerRun, paragraph, textStyle, nativeFontMap) is { } width) {
                if (info.Value.LevelSuffix == WordListLevelSuffix.Space)
                    width += ResolveNativeListSpaceSuffixWidth(paragraph, nativeDefaults, nativeFontMap);
                style.FirstLineIndent -= global::OfficeIMO.OfficeLength.Points(GetNativeMarkerAnchorShift(info.Value, width));
            }
        }

        // Word formats a number as the paragraph mark, over which the numbering level lays its own properties.
        private static NativeResolvedTextStyle ResolveNativeListMarkerTextStyle(WordParagraph paragraph,
            NativeTableRunStyleDefaults tableRunStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) =>
            ResolveNativeTextRunStyle(paragraph.ParagraphMarkRunView(), paragraph, tableRunStyleDefaults, nativeDefaults, nativeFontMap);

        private static PdfCore.PdfTextRun CreateNativeListMarkerTextRun(
            string marker,
            WordParagraph paragraph,
            NativeResolvedTextStyle textStyle,
            NativeFontMap? nativeFontMap,
            bool includeSuffix = true,
            bool former = false) {
            WordDocumentTraversal.ListInfo? info = WordDocumentTraversal.GetListInfo(paragraph);
            NativeListMarkerRevision? revision = GetNativeListMarkerRevision(paragraph);
            double? size = textStyle.EffectiveFontSize;
            if (former) {
                OfficeXmlNode properties = paragraph.Node().WChild("pPr");
                info = info?.Former?.Info;
                revision = new NativeListMarkerRevision(deleted: true, properties.WChild("pPrChange"), coversSuffix: false);
                // The old label has the size its paragraph mark had.
                size = properties.WChild("rPr").WChild("rPrChange").WChild("rPr").WChild("sz").WInt32("val") / 2D ?? size;
            }
            bool struck = (info?.MarkerStrike ?? textStyle.Strike) || revision?.Deleted == true;
            if (info == null) {
                return textStyle.ApplyTo(new PdfCore.PdfTextRun(marker + (includeSuffix ? " " : string.Empty), bold: textStyle.Bold,
                    underline: revision?.Deleted == false, strikethrough: struck, color: revision?.Color ?? textStyle.MarkerColor,
                    italic: textStyle.Italic, fontSize: ((double?)(textStyle.FontSize) is double physicalLength1 ? global::OfficeIMO.OfficeLength.Points(physicalLength1) : (global::OfficeIMO.OfficeLength?)null), standardFont: textStyle.Font,
                    fontFamily: textStyle.FontFamily));
            }

            marker = ApplyNativeListMarkerCase(marker, info.Value, textStyle);
            // Only the numbering level underlines a number; the underline of its paragraph's text leaves it out.
            OfficeTextDecorationStyle underline = revision?.Deleted == false ? revision.Value.Style
                : MapNativeUnderlineStyle(info.Value.MarkerUnderline) ?? OfficeTextDecorationStyle.None;
            string suffix = includeSuffix ? ResolveNativeInlineListMarkerSuffix(info.Value.LevelSuffix) : string.Empty;
            // The gap of a run that holds it too is a space of the text font.
            (string Code, string Family)? symbol = includeSuffix ? null : GetNativeListMarkerSymbol(info.Value, marker, nativeFontMap);
            return ApplyNativePictureBullet(ResolveNativeListMarkerTextSpacing(info.Value, textStyle.ListMarkerTextSpacing).ApplyTo(new PdfCore.PdfTextRun(
                (symbol?.Code ?? marker) + suffix,
                bold: info.Value.MarkerBold ?? textStyle.Bold,
                underline: revision?.Deleted == false || underline != OfficeTextDecorationStyle.None,
                color: revision?.Color ?? ParseNativeColor(info.Value.MarkerColorHex) ?? textStyle.MarkerColor,
                italic: info.Value.MarkerItalic ?? textStyle.Italic,
                strikethrough: struck,
                fontSize: ((double?)(info.Value.MarkerFontSize ?? size) is double physicalLength2 ? global::OfficeIMO.OfficeLength.Points(physicalLength2) : (global::OfficeIMO.OfficeLength?)null),
                standardFont: ResolveNativeListMarkerFont(info.Value, marker, textStyle, nativeFontMap),
                fontFamily: symbol?.Family ?? (nativeFontMap != null
                    ? ResolveNativeListMarkerFontFamily(info.Value, marker, textStyle, nativeFontMap)
                    : textStyle.FontFamily), strikethroughStyle: revision?.Deleted == true ? revision.Value.Style : struck ? textStyle.StrikeStyle : OfficeTextDecorationStyle.None,
                underlineStyle: underline) { ContributesLineBoxDescent = false }, textStyle.EffectiveFontSize), info.Value, nativeFontMap);
        }

        /// <summary>
        /// The code of a symbol font's bullet and the family that draws it, as in Word, when that font is available; otherwise null,
        /// and the text font draws the character the bullet stands for.
        /// </summary>
        private static (string Code, string Family)? GetNativeListMarkerSymbol(WordDocumentTraversal.ListInfo info, string marker, NativeFontMap? nativeFontMap) {
            if (nativeFontMap == null || info.Ordered || info.PictureBulletId.HasValue || info.LevelText?.Trim() is not { Length: 1 } text ||
                text[0] is not (>= '\u0021' and <= '\u00FF' or >= '\uF021' and <= '\uF0FF') ||
                !WordDocumentTraversal.ShouldUseTextFontForMarker(info, marker) ||
                !nativeFontMap.TryGetNamedFontFamily(info.MarkerFontFamily, out string? family)) return null;
            char code = (char)(0xF000 | text[0]);
            return nativeFontMap.DrawsSymbolCode(family!, code) ? (code.ToString(), family!) : null;
        }

        /// <summary>The gap a tab leaves between a list label and its text, ruled like a label whose change covers it.</summary>
        private static PdfCore.PdfTextRun CreateNativeListMarkerGap(PdfCore.PdfInlineBox gap, WordParagraph paragraph, PdfCore.PdfTextRun marker) =>
            GetNativeListMarkerRevision(paragraph) is { CoversSuffix: true }
                ? PdfCore.PdfTextRun.Inline(gap, marker) : PdfCore.PdfTextRun.Inline(gap);

        // Word sizes the marker's line from the numbering level's font even when the
        // marker paints as a Unicode bullet in the text font, as Symbol bullets do.
        // Like the marker itself, the strut adds ascent but no descent.
        // The picture of a picture bullet sizes the line alone.
        private static PdfCore.PdfTextRun? CreateNativeListMarkerFontStrut(string marker, WordParagraph paragraph,
            PdfCore.PdfTextRun markerRun, NativeFontMap? nativeFontMap) {
            WordDocumentTraversal.ListInfo? info = WordDocumentTraversal.GetListInfo(paragraph);
            if (info == null || markerRun.InlineElement != null) return null;
            if (ResolveNativeListMarkerFontStrut(info.Value, marker, markerRun.FontFamily, markerRun.StandardFont, nativeFontMap)
                is not { } font) return null;
            // The numbering font alone sizes the marker's line, so the glyph painted in its place adds no height of its own.
            markerRun.ScriptLineBox = new PdfCore.PdfScriptLineBox(double.Epsilon, 0D);
            return new PdfCore.PdfTextRun(string.Empty, bold: markerRun.Bold, italic: markerRun.Italic,
                fontSize: markerRun.FontSize, standardFont: font.Slot, fontFamily: font.Family) {
                IsLineBoxStrut = true, ContributesLineBoxDescent = false
            };
        }

        // The numbering font resolves like any other run font: a named family, or the standard
        // font slot it is registered in. A strut is needed only when that differs from the painted font.
        private static (string? Family, PdfCore.PdfStandardFont? Slot)? ResolveNativeListMarkerFontStrut(
            WordDocumentTraversal.ListInfo info, string marker, string? paintedFamily, PdfCore.PdfStandardFont? paintedSlot,
            NativeFontMap? nativeFontMap) {
            if (nativeFontMap == null || !WordDocumentTraversal.ShouldUseTextFontForMarker(info, marker)) return null;
            if (nativeFontMap.TryGetNamedFontFamily(info.MarkerFontFamily, out string? family))
                return string.Equals(family, paintedFamily, StringComparison.OrdinalIgnoreCase) ? null : (family, null);
            if (!nativeFontMap.TryGetFontSlot(info.MarkerFontFamily, out PdfCore.PdfStandardFont slot)) return null;
            return paintedFamily == null && paintedSlot.HasValue &&
                PdfCore.PdfStandardFontMapper.GetFontFamily(paintedSlot.Value) == slot ? null : (null, slot);
        }

        private static double EstimateNativeListMarkerWidth(string marker, double fontSize, NativeTextSpacing textSpacing = default) {
            if (string.IsNullOrEmpty(marker)) {
                return 0D;
            }

            double width = 0D;
            foreach (char ch in marker) {
                if (char.IsDigit(ch) || char.IsLetter(ch)) {
                    width += fontSize * 0.56D;
                } else if (char.IsWhiteSpace(ch)) {
                    width += fontSize * 0.28D;
                } else if (ch == '.' || ch == ')' || ch == '(') {
                    width += fontSize * 0.28D;
                } else if (ch == '\u2022' || ch == '\u25CF' || ch == '\u25E6') {
                    width += fontSize * 0.36D;
                } else {
                    width += fontSize * 0.5D;
                }
            }

            return width * (textSpacing.WidthPercentage ?? 100D) / 100D
                + marker.Length * (textSpacing.CharacterSpacing ?? 0D);
        }

        private static bool NativeListStylesEquivalent(PdfCore.PdfListStyle? left, PdfCore.PdfListStyle? right) {
            if (ReferenceEquals(left, right)) {
                return true;
            }

            if (left == null || right == null) {
                return false;
            }

            return NullableDoubleEquals((left.FontSize?.ToPoints()), (right.FontSize?.ToPoints())) &&
                   NullableDoubleEquals(left.LineHeight, right.LineHeight) &&
                   NativeLineSpacingsEquivalent(left.LayoutLineSpacing, right.LayoutLineSpacing) &&
                   DoubleEquals(left.IndentStart.ToPoints(), right.IndentStart.ToPoints()) &&
                   NullableDoubleEquals((left.MarkerGap?.ToPoints()), (right.MarkerGap?.ToPoints())) &&
                   NullableDoubleEquals((left.MarkerWidth?.ToPoints()), (right.MarkerWidth?.ToPoints())) &&
                   left.MarkerAlignsAtIndent == right.MarkerAlignsAtIndent &&
                   Equals(left.MarkerFeatureSettings, right.MarkerFeatureSettings) &&
                   DoubleEquals(left.SpacingBefore.GetValueOrDefault().ToPoints(), right.SpacingBefore.GetValueOrDefault().ToPoints()) &&
                   NullableDoubleEquals((left.SpacingAfter?.ToPoints()), (right.SpacingAfter?.ToPoints())) &&
                   NullableDoubleEquals((left.ItemSpacing?.ToPoints()), (right.ItemSpacing?.ToPoints())) &&
                   left.MarkerColor.Equals(right.MarkerColor) &&
                   left.MarkerAlignment == right.MarkerAlignment &&
                   left.MarkerFont == right.MarkerFont &&
                   string.Equals(left.MarkerFontFamily, right.MarkerFontFamily, StringComparison.OrdinalIgnoreCase) &&
                   NullableDoubleEquals((left.MarkerFontSize?.ToPoints()), (right.MarkerFontSize?.ToPoints())) &&
                   left.MarkerBold == right.MarkerBold &&
                   left.MarkerItalic == right.MarkerItalic &&
                   left.Color.Equals(right.Color) &&
                   left.KeepTogether == right.KeepTogether &&
                   left.WidowControl == right.WidowControl &&
                   left.SuppressLineNumbers == right.SuppressLineNumbers &&
                   left.KeepTogetherOverflow == right.KeepTogetherOverflow &&
                   left.KeepWithNext == right.KeepWithNext &&
                   left.JustificationMode == right.JustificationMode &&
                   left.JustifyExplicitLineBreaks == right.JustifyExplicitLineBreaks &&
                   left.JustifyLastLine == right.JustifyLastLine &&
                   left.AlignJustifiedRemainderRight == right.AlignJustifiedRemainderRight &&
                   left.UseWordJustificationSpacing == right.UseWordJustificationSpacing;
        }

        private static bool NativeLineSpacingsEquivalent(PdfCore.PdfLineSpacing? left, PdfCore.PdfLineSpacing? right) =>
            ReferenceEquals(left, right) || left != null && right != null &&
            left.Rule == right.Rule && NullableDoubleEquals(left.Height?.ToPoints(), right.Height?.ToPoints()) &&
            NullableDoubleEquals(left.MultipleValue, right.MultipleValue) &&
            DoubleEquals(left.NaturalMultiplier, right.NaturalMultiplier) &&
            NullableDoubleEquals(left.FontLineBoxMultiplier, right.FontLineBoxMultiplier) &&
            NullableDoubleEquals(left.LineGridPitch, right.LineGridPitch) &&
            left.FontAlignment == right.FontAlignment &&
            DoubleEquals(left.FontAlignmentPointsPerPixel, right.FontAlignmentPointsPerPixel) &&
            NullableDoubleEquals(left.FixedLineBoxBaselineOffset, right.FixedLineBoxBaselineOffset);

        private static bool NullableDoubleEquals(double? left, double? right) {
            if (left.HasValue != right.HasValue) {
                return false;
            }

            return !left.HasValue || DoubleEquals(left.Value, right!.Value);
        }

        private static bool DoubleEquals(double left, double right) =>
            Math.Abs(left - right) < 0.001D;

        private static PdfCore.PdfStandardFont? ResolveNativeListMarkerFont(WordDocumentTraversal.ListInfo info, string marker, NativeResolvedTextStyle markerTextStyle, NativeFontMap? nativeFontMap) {
            if (ShouldUseNativeListTextFontForNormalizedMarker(info, marker)) {
                return markerTextStyle.Font;
            }

            return TryResolveNativeMappedFont(info.MarkerFontFamily, nativeFontMap, out PdfCore.PdfStandardFont markerFont)
                ? markerFont
                : markerTextStyle.Font;
        }

        private static string? ResolveNativeListMarkerFontFamily(WordDocumentTraversal.ListInfo info, string marker, NativeResolvedTextStyle markerTextStyle, NativeFontMap nativeFontMap) {
            if (ShouldUseNativeListTextFontForNormalizedMarker(info, marker)) {
                return markerTextStyle.FontFamily;
            }

            if (nativeFontMap.TryGetNamedFontFamily(info.MarkerFontFamily, out string? markerFamily)) {
                return markerFamily;
            }

            if (nativeFontMap.TryGetFontSlot(info.MarkerFontFamily, out _)) return null;

            return markerTextStyle.FontFamily;
        }

        private static bool ShouldUseNativeListTextFontForNormalizedMarker(WordDocumentTraversal.ListInfo info, string marker) {
            return WordDocumentTraversal.ShouldUseTextFontForMarker(info, marker);
        }

        private static global::OfficeIMO.OfficeAlignment? MapNativeListMarkerAlign(string? value) {
            if (value == null) {
                return null;
            }

            if (value == "center") {
                return global::OfficeIMO.OfficeAlignment.Center;
            }

            if (value == "right") {
                return global::OfficeIMO.OfficeAlignment.Right;
            }

            return value == "left" ? global::OfficeIMO.OfficeAlignment.Left : null;
        }

        private static global::OfficeIMO.OfficeAlignment? MapNativeListMarkerAlign(OfficeHorizontalAlignment? value) =>
            MapNativeListMarkerAlign(value?.ToOpenXmlToken());

        private static List<WordParagraph> GetNativeRuns(WordParagraph paragraph, bool includeInlineContentControls = false,
            Dictionary<OfficeXmlNode, OfficeXmlNode>? markupRunSources = null) {
            OfficeXmlNode source = paragraph.Node();
            if (source.IsNone) {
                return new List<WordParagraph>();
            }

            var runs = new List<WordParagraph>();
            var fieldVisibility = WordConverterNodes.FieldVisibilityForParagraph(source);
            AddNativeVisibleRuns(runs, paragraph, source, default, fieldVisibility, includeInlineContentControls, markupRunSources);

            return runs;
        }

        private static void AddNativeVisibleRuns(List<WordParagraph> runs, WordParagraph paragraph,
            OfficeXmlNode container, OfficeXmlNode hyperlink,
            WordComplexFieldRunVisibility fieldVisibility, bool includeInlineContentControls = false,
            Dictionary<OfficeXmlNode, OfficeXmlNode>? markupRunSources = null) {
            const int maxDepth = 128;
            const int maxElements = 1_000_000;
            int visited = 0;
            OfficeXmlNode paragraphNode = paragraph.Node();
            // Inside a form field that shows its state in place of the result it stores.
            int formFieldDepth = 0;
            var pending = new Stack<(OfficeXmlNode Next, OfficeXmlNode Hyperlink, int Depth)>();
            pending.Push((container.FirstChild, hyperlink, 0));
            while (pending.Count > 0) {
                var frame = pending.Pop();
                if (frame.Next.IsNone) continue;
                pending.Push((frame.Next.NextSibling, frame.Hyperlink, frame.Depth));
                if (++visited > maxElements)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Word, "MaxParagraphElements", maxElements, message:
                        "A paragraph has more than 1,000,000 runs and other inline elements, the PDF export limit for one paragraph.");
                OfficeXmlNode element = frame.Next;
                OfficeXmlNode nested = default;
                OfficeXmlNode nestedHyperlink = frame.Hyperlink;
                if (element.IsW("r") && (formFieldDepth > 0 || element.WElements("fldChar").Any(IsNativeRenderedLegacyFormField))) {
                    AddNativeLegacyFormFieldRuns(runs, paragraph, element, frame.Hyperlink, fieldVisibility, ref formFieldDepth, markupRunSources);
                } else if (element.IsW("r")) {
                    OfficeXmlNode visibleRun = fieldVisibility.GetVisibleRunNode(element, out var visibleSourceChildren);
                    bool ruby = visibleRun == element && element.WChild("ruby").Exists;
                    OfficeXmlNode markupRun = visibleRun.IsNone || ruby ? element : ApplyNativeTrackedChangeMarkup(element);
                    if (ruby)
                        AddNativeRubyBaseRuns(runs, paragraph, element, frame.Hyperlink, markupRunSources);
                    else if (visibleRun.Exists && markupRun != element) {
                        if (markupRunSources != null) markupRunSources[markupRun] = element;
                        AppendNativeVisibleRunContent(runs, paragraph._document.RunView(paragraphNode, markupRun, frame.Hyperlink));
                    } else if (visibleRun.Exists)
                        AppendNativeVisibleRunContent(runs, paragraph._document.RunView(paragraphNode, element, frame.Hyperlink,
                            visibleRun == element ? default : visibleRun, visibleSourceChildren));
                } else if (element.IsW("br")) {
                    // Some producers write a break beside the runs instead of inside one. Word still breaks there.
                    if (!fieldVisibility.IsVisible || formFieldDepth > 0) continue;
                    OfficeXmlNode breakRun = paragraphNode.CreateElement(WordXml.W, "r");
                    breakRun.Append(element.Clone());
                    AppendNativeVisibleRunContent(runs, paragraph._document.RunView(paragraphNode, breakRun, frame.Hyperlink));
                } else if (element.IsW("hyperlink")) {
                    nested = element;
                    nestedHyperlink = element;
                } else if (element.IsW("fldSimple")) {
                    if (fieldVisibility.IsVisible)
                        nested = element;
                    else
                        fieldVisibility.ObserveDescendantRuns(element);
                } else if (element.IsW("sdt") && formFieldDepth > 0) {
                    // The stored result is not drawn, but it can hold the end of the field.
                    nested = element.WChild("sdtContent");
                } else if (element.IsW("sdt")) {
                    OfficeXmlNode sdtRun = element;
                    if (includeInlineContentControls && CanProjectNativeInlineContentControl(element)) {
                        if (fieldVisibility.IsVisible) {
                            if (IsNativeCheckBoxControl(sdtRun) ? HasOnlyUnknownNativeSymbols(sdtRun) : GetNativeSdtText(sdtRun) == null)
                                runs.Add(CreateNativeInlineControlFallbackRun(paragraph, element, frame.Hyperlink));
                            else nested = element.WChild("sdtContent");
                        } else fieldVisibility.ObserveDescendantRuns(element);
                    } else if (!IsNativeSimpleTextContentControl(sdtRun)) {
                        fieldVisibility.ObserveDescendantRuns(element);
                    } else if (HasNativeFieldMark(element)) {
                        nested = element.WChild("sdtContent");
                    } else if (fieldVisibility.IsVisible) {
                        nested = element.WChild("sdtContent");
                    }
                } else {
                    nested = GetNativeInlineContainer(element);
                }
                if (nested.IsNone) continue;
                if (frame.Depth >= maxDepth)
                    throw new InvalidDataException("Word visible run nesting exceeds the PDF export limit.");
                pending.Push((nested.FirstChild, nestedHyperlink, frame.Depth + 1));
            }
        }

        /// <summary>
        /// A new run, made in <paramref name="context"/>'s part, that shows <paramref name="value"/> with the formatting
        /// of the control's first cached run.
        /// </summary>
        private static OfficeXmlNode CreateNativeResolvedSdtRun(OfficeXmlNode context, OfficeXmlNode sdtRun, string value) {
            OfficeXmlNode sourceRun = EnumerateNativeStoryContent(sdtRun.WChild("sdtContent"), removed: true).FirstOrDefault(node => node.IsW("r"));
            OfficeXmlNode resolvedRun = context.CreateElement(WordXml.W, "r");
            OfficeXmlNode sourceProperties = sourceRun.WChild("rPr");
            if (sourceProperties.Exists) {
                resolvedRun.Append(sourceProperties.Clone());
            }

            OfficeXmlNode text = resolvedRun.CreateElement(WordXml.W, "t");
            text.SetInnerText(value);
            text.SetAttribute(WordXml.Xml, "space", "preserve");
            resolvedRun.Append(text);
            return resolvedRun;
        }

    }
}
