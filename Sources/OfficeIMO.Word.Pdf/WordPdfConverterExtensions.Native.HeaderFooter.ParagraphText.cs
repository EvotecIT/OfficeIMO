using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private const double MaximumNativeHeaderFooterListOffsetPoints = 14_400D;
        private const int MaximumNativeHeaderFooterListSpacingCharacters = 8_192;

        private static void AddNativeHeaderFooterParagraphText(NativeHeaderFooterText parts, WordParagraph paragraph, IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, NativeHeaderFooterZone? forcedZone = null, NativeFontMap? nativeFontMap = null) {
            WordTextBox? textBox = GetNativeParagraphTextBox(paragraph, out _);
            string? text = GetNativeHeaderFooterParagraphText(paragraph, listMarkers, out PdfCore.PdfPageNumberStyle? pageNumberStyle, out NativeHeaderFooterZone? zoneOverride);
            IReadOnlyList<NativeHeaderFooterStyledReplacement>? replacements = textBox == null
                ? CreateNativeHeaderFooterSpacingReplacements(paragraph, nativeFontMap)
                : CreateNativeHeaderFooterTextBoxReplacements(paragraph, listMarkers, nativeFontMap, out _);
            AddNativeHeaderFooterResolvedParagraphText(parts, paragraph, text, pageNumberStyle, forcedZone ?? zoneOverride, listMarkers, nativeFontMap, replacements);
        }

        private static void AddNativeHeaderFooterResolvedParagraphText(
            NativeHeaderFooterText parts,
            WordParagraph paragraph,
            string? text,
            PdfCore.PdfPageNumberStyle? pageNumberStyle,
            NativeHeaderFooterZone? resolvedZone,
            IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers,
            NativeFontMap? nativeFontMap,
            IReadOnlyList<NativeHeaderFooterStyledReplacement>? replacements = null) {
            string resolvedText = text ?? string.Empty;
            PdfCore.PdfTextRun? markerRun = null;
            PdfCore.PdfTextRun? contentStyleRun = null;
            WordDocumentTraversal.ListInfo? listInfo = WordDocumentTraversal.GetListInfo(paragraph);
            if (listInfo != null && listMarkers.TryGetValue(paragraph, out var marker)) {
                string serializedPrefix = marker.Marker + ResolveNativeInlineListMarkerSuffix(listInfo.Value.LevelSuffix);
                if (serializedPrefix.Length > 0 && resolvedText.StartsWith(serializedPrefix, StringComparison.Ordinal)) {
                    resolvedText = resolvedText.Substring(serializedPrefix.Length);
                }

                NativeResolvedTextStyle textStyle = ResolveNativeTextRunStyle(paragraph, nativeFontMap: nativeFontMap);
                (double MarkerOffset, double TextOffset) offsets = ResolveNativeHeaderFooterListOffsets(paragraph, listInfo.Value);
                if (!string.IsNullOrEmpty(marker.Marker)) {
                    markerRun = CreateNativeHeaderFooterListMarkerTextRun(
                        marker.Marker,
                        paragraph,
                        listInfo.Value,
                        textStyle,
                        nativeFontMap,
                        offsets.MarkerOffset,
                        offsets.TextOffset);
                } else if (!string.IsNullOrEmpty(resolvedText) && offsets.TextOffset > 0D) {
                    contentStyleRun = CreateNativeHeaderFooterStyledTextRun(resolvedText, textStyle, offsets.TextOffset);
                }
            }

            if (string.IsNullOrWhiteSpace(resolvedText) && markerRun == null) {
                if (resolvedZone.HasValue) {
                    parts.Append(resolvedZone.Value, string.Empty, pageNumberStyle, markerRun: null, contentStyleRun: null);
                }
                return;
            }

            NativeResolvedTextStyle paragraphTextStyle = ResolveNativeTextRunStyle(paragraph, nativeFontMap: nativeFontMap);
            if (contentStyleRun == null && HasNativeTextSpacing(paragraphTextStyle.TextSpacing)) {
                contentStyleRun = CreateNativeHeaderFooterStyledTextRun(resolvedText, paragraphTextStyle, 0D);
            }

            if (resolvedZone.HasValue) {
                parts.Append(resolvedZone.Value, resolvedText, pageNumberStyle, markerRun, contentStyleRun, replacements);
                return;
            }

            // The header zones are not justified; justified text keeps to the paragraph's starting side.
            string? alignment = ResolveNativeUnjustifiedJustification(paragraph);
            if (string.Equals(alignment, "center", StringComparison.Ordinal)) {
                parts.AppendCenter(resolvedText, pageNumberStyle, markerRun, contentStyleRun, replacements);
            } else if (string.Equals(alignment, "right", StringComparison.Ordinal)) {
                parts.AppendRight(resolvedText, pageNumberStyle, markerRun, contentStyleRun, replacements);
            } else {
                parts.AppendLeft(resolvedText, pageNumberStyle, markerRun, contentStyleRun, replacements);
            }
        }

        private static (double MarkerOffset, double TextOffset) ResolveNativeHeaderFooterListOffsets(
            WordParagraph paragraph,
            WordDocumentTraversal.ListInfo info) {
            (double textOffset, double firstLineOffset) = ResolveNativeListIndentation(paragraph, GetNativeParagraphStyleDefaults(paragraph), info);
            double markerOffset = Math.Max(0D, textOffset + Math.Min(0D, firstLineOffset));
            return (
                Math.Min(MaximumNativeHeaderFooterListOffsetPoints, markerOffset),
                Math.Min(MaximumNativeHeaderFooterListOffsetPoints, Math.Max(0D, textOffset)));
        }

        private static PdfCore.PdfTextRun CreateNativeHeaderFooterListMarkerTextRun(
            string marker,
            WordParagraph paragraph,
            WordDocumentTraversal.ListInfo info,
            NativeResolvedTextStyle textStyle,
            NativeFontMap? nativeFontMap,
            double markerOffset,
            double textOffset) {
            PdfCore.PdfTextRun styledMarker = CreateNativeListMarkerTextRun(marker, paragraph, textStyle, nativeFontMap);
            double markerFontSize = (styledMarker.FontSize?.ToPoints()) ?? textStyle.FontSize ?? 12D;
            NativeTextSpacing markerSpacing = ResolveNativeListMarkerTextSpacing(info, textStyle.ListMarkerTextSpacing);
            double markerWidth = EstimateNativeListMarkerWidth(marker, markerFontSize, markerSpacing);
            double markerColumnWidth = Math.Max(markerWidth, Math.Max(0D, textOffset - markerOffset));
            double alignmentOffset = info.Alignment switch {
                OfficeHorizontalAlignment.Right => Math.Max(0D, markerColumnWidth - markerWidth),
                OfficeHorizontalAlignment.Center => Math.Max(0D, (markerColumnWidth - markerWidth) / 2D),
                _ => 0D
            };
            double resolvedMarkerOffset = Math.Min(
                MaximumNativeHeaderFooterListOffsetPoints,
                markerOffset + alignmentOffset);
            string suffix = ResolveNativeHeaderFooterListMarkerSuffix(
                info.LevelSuffix,
                info.Alignment,
                marker,
                markerFontSize,
                resolvedMarkerOffset,
                textOffset,
                markerSpacing);
            return CloneNativeHeaderFooterTextRun(styledMarker, CapitalizeNativeListMarker(marker, info,
                    ResolveNativeListMarkerTextStyle(paragraph, default, GetNativeDocumentDefaults(paragraph._document), nativeFontMap)) + suffix)
                .WithHorizontalOffset(resolvedMarkerOffset);
        }

        private static string ResolveNativeHeaderFooterListMarkerSuffix(
            WordListLevelSuffix? suffix,
            OfficeHorizontalAlignment? justification,
            string marker,
            double markerFontSize,
            double markerOffset,
            double textOffset, NativeTextSpacing textSpacing = default) {
            bool leftJustified = justification != OfficeHorizontalAlignment.Right &&
                                 justification != OfficeHorizontalAlignment.Center;
            if (leftJustified && suffix == WordListLevelSuffix.Nothing) {
                return string.Empty;
            }
            if (leftJustified && suffix == WordListLevelSuffix.Space) {
                return " ";
            }

            double spaceWidth = Math.Max(0.01D, EstimateNativeListMarkerWidth(" ", markerFontSize, textSpacing));
            double desiredGap = Math.Max(0D, textOffset - markerOffset - EstimateNativeListMarkerWidth(marker, markerFontSize, textSpacing));
            if (suffix == WordListLevelSuffix.Space) {
                desiredGap += spaceWidth;
            }
            if (desiredGap <= spaceWidth * 0.001D) {
                return string.Empty;
            }
            int spaceCount = Math.Max(1, (int)Math.Ceiling(desiredGap / spaceWidth));
            return new string(' ', Math.Min(MaximumNativeHeaderFooterListSpacingCharacters, spaceCount));
        }

        private static PdfCore.PdfTextRun CreateNativeHeaderFooterStyledTextRun(
            string text,
            NativeResolvedTextStyle style,
            double horizontalOffset) =>
            style.ApplyTo(new PdfCore.PdfTextRun(
                text.Replace('\t', ' '),
                bold: style.Bold,
                underline: style.Underline,
                color: style.Color,
                italic: style.Italic,
                strikethrough: style.Strike,
                fontSize: ((double?)(style.FontSize) is double physicalLength1 ? global::OfficeIMO.OfficeLength.Points(physicalLength1) : (global::OfficeIMO.OfficeLength?)null),
                standardFont: style.Font,
                baseline: style.Baseline,
                backgroundColor: style.BackgroundColor,
                fontFamily: style.FontFamily,
                underlineStyle: style.UnderlineStyle,
                strikethroughStyle: style.StrikeStyle)
            .WithHorizontalOffset(horizontalOffset));

        private static PdfCore.PdfTextRun CloneNativeHeaderFooterTextRun(PdfCore.PdfTextRun source, string text) =>
            CopyNativeTextSpacing(source, new PdfCore.PdfTextRun(
                text.Replace('\t', ' '),
                source.Bold,
                source.Underline,
                source.Color,
                source.Italic,
                source.Strikethrough,
                source.FontSize,
                source.StandardFont,
                baseline: source.Baseline,
                backgroundColor: source.BackgroundColor,
                fontFamily: source.FontFamily,
                underlineStyle: source.UnderlineStyle,
                strikethroughStyle: source.StrikethroughStyle,
                decorationColor: source.DecorationColor)
            .WithFeatureSettings(source.FeatureSettings)
            .WithHorizontalOffset(source.HorizontalOffset));

        private static string? GetNativeHeaderFooterParagraphText(
            WordParagraph paragraph,
            IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers,
            out PdfCore.PdfPageNumberStyle? pageNumberStyle,
            int textBoxDepth = 0) {
            return GetNativeHeaderFooterParagraphText(paragraph, listMarkers, out pageNumberStyle, out _, textBoxDepth);
        }

        private static string? GetNativeHeaderFooterParagraphText(
            WordParagraph paragraph,
            IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers,
            out PdfCore.PdfPageNumberStyle? pageNumberStyle,
            out NativeHeaderFooterZone? zoneOverride,
            int textBoxDepth = 0) {
            zoneOverride = null;
            WordTextBox? numberedTextBox = GetNativeParagraphTextBox(paragraph, out _);
            if (numberedTextBox != null && GetNativeTextBoxParagraphs(numberedTextBox).Any(inner => inner.IsListItem)) {
                zoneOverride = MapNativeTextBoxHeaderFooterZone(numberedTextBox.HorizontalAlignment);
            } else if (numberedTextBox != null && numberedTextBox.AnchorNode().Exists &&
                IsNativeShapeGroupDrawing(numberedTextBox.DrawingNode())) {
                // A grouped page-number block is positioned by its anchor, not by the paragraph.
                zoneOverride = MapNativeTextBoxHeaderFooterZone(numberedTextBox.HorizontalAlignment);
            }
            if (numberedTextBox != null) {
                // Serialize text and its styled replacements from the same source
                // walk. Text equality cannot identify a box among repeated text.
                CreateNativeHeaderFooterTextBoxReplacements(paragraph, listMarkers, null, out string textBoxContent, textBoxDepth);
                TryBuildNativeHeaderFooterParagraphText(paragraph, out _, out pageNumberStyle);
                return PrependNativeHeaderFooterListMarker(paragraph,
                    AppendNativeHeaderFooterSupplementalText(textBoxContent, paragraph), listMarkers, textBoxDepth);
            }
            if (TryBuildNativeHeaderFooterParagraphText(paragraph, out string? mixedText, out pageNumberStyle)) {
                return PrependNativeHeaderFooterListMarker(paragraph, AppendNativeHeaderFooterSupplementalText(mixedText, paragraph), listMarkers, textBoxDepth);
            }

            if (TryGetNativeHeaderFooterFieldToken(paragraph, out string? fieldToken, out pageNumberStyle)) {
                return PrependNativeHeaderFooterListMarker(paragraph, AppendNativeHeaderFooterSupplementalText(fieldToken, paragraph), listMarkers, textBoxDepth);
            }

            pageNumberStyle = null;
            if (paragraph.IsHyperlink && paragraph.Hyperlink != null && !IsNativeHiddenTextRun(paragraph)) {
                string linkedText = string.Concat(GetNativeRuns(paragraph)
                    .Where(run => run.HyperlinkNode() == paragraph.HyperlinkNode() && !IsNativeHiddenTextRun(run, paragraph))
                    .Select(run => ApplyNativeTextTransform(run.Text, run, paragraph)));
                return PrependNativeHeaderFooterListMarker(paragraph,
                    AppendNativeHeaderFooterSupplementalText(linkedText, paragraph), listMarkers, textBoxDepth);
            }

            List<WordParagraph> runs = GetNativeRuns(paragraph);
            string? text = runs.Count > 0
                ? string.Concat(runs.Where(run => !IsNativeHiddenTextRun(run, paragraph)).Select(run => ApplyNativeTextTransform(run.Text, run, paragraph)))
                : IsNativeHiddenTextRun(paragraph) || paragraph.Node().HasDescendant(WordXml.W, "fldChar") ||
                    !WordConverterNodes.FieldVisibilityForParagraph(paragraph.Node()).IsVisible
                    ? string.Empty : ApplyNativeTextTransform(paragraph.Text, paragraph);
            text = AppendNativeHeaderFooterSupplementalText(text, paragraph);
            return PrependNativeHeaderFooterListMarker(paragraph, text, listMarkers, textBoxDepth);
        }

        private static string? PrependNativeHeaderFooterListMarker(
            WordParagraph paragraph,
            string? text,
            IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers,
            int textBoxDepth) {
            if (string.IsNullOrWhiteSpace(text)) return text;
            string resolvedText = text!;
            if (!paragraph.IsListItem) return resolvedText;
            return listMarkers.TryGetValue(paragraph, out var marker) && !string.IsNullOrEmpty(marker.Marker)
                ? marker.Marker + ResolveNativeInlineListMarkerSuffix(WordDocumentTraversal.GetListInfo(paragraph)?.LevelSuffix) + resolvedText
                : resolvedText;
        }

        private static void EnsureNativeHeaderFooterTextBoxDepth(int textBoxDepth) {
            if (textBoxDepth >= MaximumNativeHeaderFooterTextBoxNestingDepth) {
                throw new InvalidDataException(
                    $"Header or footer text-box nesting exceeds the supported limit of {MaximumNativeHeaderFooterTextBoxNestingDepth} levels.");
            }
        }

        private static string? AppendNativeHeaderFooterSupplementalText(string? text, WordParagraph paragraph) {
            text = AppendNativeHeaderFooterEquationText(text, paragraph);
            text = AppendNativeHeaderFooterFormControlText(text, paragraph);
            text = AppendNativeHeaderFooterTextPathText(text, paragraph);
            return AppendNativeHeaderFooterRepeatingSectionText(text, paragraph);
        }

        private static string? AppendNativeHeaderFooterEquationText(string? text, WordParagraph paragraph) {
            IReadOnlyList<WordEquationOccurrence> occurrences = paragraph._document.EquationOccurrences(paragraph.Node());
            if (occurrences.Count > 0) {
                string orderedText = AppendNativeTextWithEquation(text ?? string.Empty, paragraph);
                if (!string.IsNullOrWhiteSpace(orderedText)) {
                    return orderedText;
                }
                if (paragraph.Node().Descendants(WordXml.M, "oMath").All(equation => IsNativeHiddenEquation(paragraph._document, equation))) return text;
            }

            string? equationText = GetNativeEquationText(paragraph);
            if (string.IsNullOrWhiteSpace(equationText)) {
                return text;
            }

            var builder = new StringBuilder(text ?? string.Empty);
            string currentText = builder.ToString();
            AppendNativeHeaderFooterSupplementalValue(builder, ref currentText, equationText, skipIfPresent: true);
            return builder.Length == 0 ? text : builder.ToString();
        }

        /// <summary>Appends the values of the controls that have no place in the text. With <paramref name="inlineFields"/>, most are drawn in it.</summary>
        private static string? AppendNativeHeaderFooterFormControlText(string? text, WordParagraph paragraph, bool inlineFields = false) {
            bool HasNoPlace(OfficeXmlNode control) => !inlineFields || !CanProjectNativeInlineContentControl(control);
            IReadOnlyList<OfficeXmlNode> checkBoxes = GetNativeCheckBoxControls(paragraph).Where(HasNoPlace).ToArray();
            IReadOnlyList<OfficeXmlNode> formFields = GetNativeFormFieldControls(paragraph).Where(HasNoPlace).ToArray();
            if (checkBoxes.Count == 0 && formFields.Count == 0) {
                return text;
            }

            var builder = new StringBuilder(text ?? string.Empty);
            string currentText = builder.ToString();
            foreach (OfficeXmlNode checkBox in checkBoxes) {
                AppendNativeHeaderFooterSupplementalValue(
                    builder,
                    ref currentText,
                    IsNativeCheckBoxChecked(checkBox) ? "[x]" : "[ ]",
                    skipIfPresent: false);
            }

            foreach (OfficeXmlNode formField in formFields) {
                string? value;
                if (IsNativeDatePickerControl(formField)) {
                    value = GetNativeContentControlDisplayValue(formField);
                } else {
                    IReadOnlyList<string> options = GetNativeChoiceFieldOptions(formField);
                    value = GetNativeChoiceFieldValue(formField, options);
                }

                AppendNativeHeaderFooterSupplementalValue(builder, ref currentText, value, skipIfPresent: true);
            }

            return builder.Length == 0 ? text : builder.ToString();
        }

        private static string? AppendNativeHeaderFooterTextPathText(string? text, WordParagraph paragraph) {
            IEnumerable<OfficeXmlNode> textPaths = paragraph.Node().Descendants(WordXml.V, "textpath");
            var builder = new StringBuilder(text ?? string.Empty);
            string currentText = builder.ToString();
            foreach (OfficeXmlNode textPath in textPaths) {
                if (!IsNativeVmlSwitchEnabled(GetNativeOpenXmlAttribute(textPath, "on")) ||
                    IsNativeHeaderFooterWatermarkTextPath(textPath)) {
                    continue;
                }

                AppendNativeHeaderFooterSupplementalValue(
                    builder,
                    ref currentText,
                    textPath.Attr("string") ?? GetNativeOpenXmlAttribute(textPath, "string"),
                    skipIfPresent: true);
            }

            return builder.Length == 0 ? text : builder.ToString();
        }

        private static bool IsNativeHeaderFooterWatermarkTextPath(OfficeXmlNode textPath) {
            OfficeXmlNode shape = textPath.Ancestor(WordXml.V, "shape");
            if (shape.IsNone) {
                return false;
            }

            string marker = string.Join(" ",
                shape.Attr("id"),
                GetNativeOpenXmlAttribute(shape, "name"),
                GetNativeOpenXmlAttribute(shape, "title"));
            return marker.IndexOf("watermark", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static string? AppendNativeHeaderFooterRepeatingSectionText(string? text, WordParagraph paragraph) {
            IReadOnlyList<OfficeXmlNode> controls = GetNativeRepeatingSectionControls(paragraph);
            if (controls.Count == 0) {
                return text;
            }

            var builder = new StringBuilder(text ?? string.Empty);
            string currentText = builder.ToString();
            foreach (OfficeXmlNode control in controls) {
                foreach (string itemText in GetNativeRepeatingSectionItems(control)) {
                    AppendNativeHeaderFooterSupplementalValue(builder, ref currentText, itemText, skipIfPresent: true);
                }
            }

            return builder.Length == 0 ? text : builder.ToString();
        }

        private static void AppendNativeHeaderFooterSupplementalValue(StringBuilder builder, ref string currentText, string? value, bool skipIfPresent) {
            if (string.IsNullOrWhiteSpace(value) ||
                skipIfPresent && currentText.IndexOf(value!, StringComparison.Ordinal) >= 0) {
                return;
            }

            if (builder.Length > 0 && !char.IsWhiteSpace(builder[builder.Length - 1])) {
                builder.Append(' ');
            }

            builder.Append(value);
            currentText = builder.ToString();
        }

        private static string AppendNativeTextWithEquation(string text, WordParagraph paragraph) {
            IReadOnlyList<WordEquationContentSegment> segments = GetNativeVisibleEquationContentSegments(paragraph);
            if (segments.Count == 0) {
                return text;
            }

            string orderedText = string.Concat(segments.Select(GetNativeEquationSegmentText));
            return string.IsNullOrEmpty(orderedText) ? text : orderedText;
        }

        private static IReadOnlyList<WordEquationContentSegment> GetNativeVisibleEquationContentSegments(WordParagraph paragraph) {
            IReadOnlyList<WordEquationOccurrence> occurrences = paragraph._document.EquationOccurrences(paragraph.Node());
            if (occurrences.Count == 0) return Array.Empty<WordEquationContentSegment>();

            IReadOnlyList<WordEquationContentSegment> segments = WordConverterNodes.VisibleEquationContentSegments(
                paragraph.Node(),
                occurrences,
                element => !element.IsW("r") ||
                    !IsNativeHiddenTextRun(paragraph._document.RunView(paragraph.Node(), element), paragraph),
                includeDeletedRevisions: ShowsNativeRevisionMarkup, includeDrawnContent: true);
            if (segments.Any(IsHidden)) segments = segments.Where(segment => !IsHidden(segment)).ToList();
            return NativeRunningContentScope.Value is { } context ? ShowNativeRunningFields(paragraph, segments, context) : segments;

            bool IsHidden(WordEquationContentSegment segment) =>
                segment.Equation != null && IsNativeHiddenEquation(paragraph._document, segment.EquationElement);
        }

        /// <summary>Shows what the fields beside an equation say on the page being drawn, such as its number, instead of their stored result.</summary>
        private static IReadOnlyList<WordEquationContentSegment> ShowNativeRunningFields(WordParagraph paragraph,
            IReadOnlyList<WordEquationContentSegment> segments, PdfCore.PdfRunningContentContext context) {
            var content = new List<(OfficeXmlNode Run, string Text, bool IsField, OfficeXmlNode SourceChild, PdfCore.PdfPageNumberStyle? FieldStyle)>();
            var emptyFields = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            if (!TryBuildNativeHeaderFooterParagraphText(paragraph, out _, out _, content, context, emptyFields)) return segments;
            var texts = content.GroupBy(item => item.Run).ToDictionary(run => run.Key, run => run.ToList());
            var fieldRuns = new HashSet<OfficeXmlNode>();
            var positions = new Dictionary<OfficeXmlNode, int>();
            int depth = 0;
            foreach (OfficeXmlNode node in paragraph.Node().DescendantElements()) {
                positions[node] = positions.Count;
                if (node.IsW("fldChar")) depth = Math.Max(0, depth + (node.WAttr("fldCharType") switch { "begin" => 1, "end" => -1, _ => 0 }));
                else if (node.IsW("t") && (depth > 0 || node.Ancestor(WordXml.W, "fldSimple").Exists)) fieldRuns.Add(node.Parent);
            }
            var result = new List<WordEquationContentSegment>(segments.Count);
            var shown = new HashSet<OfficeXmlNode>();
            // A field without a stored result has no segment and goes before the first one that follows it.
            var stored = new HashSet<OfficeXmlNode>(segments.Select(segment => segment.SourceElement));
            var missing = new Queue<(int Position, OfficeXmlNode Run)>();
            int last = 0;
            foreach (var item in content) {
                if (positions.TryGetValue(emptyFields.TryGetValue(item.Run, out OfficeXmlNode field) ? field : item.Run, out int position)) last = position;
                if (item.IsField && !stored.Contains(item.Run) && shown.Add(item.Run)) missing.Enqueue((last, item.Run));
            }
            foreach (WordEquationContentSegment segment in segments) {
                OfficeXmlNode run = segment.SourceElement;
                while (missing.Count > 0 && positions.TryGetValue(segment.Equation != null ? segment.EquationElement : run, out int next) && missing.Peek().Position < next)
                    AddMissingRun();
                if (segment.Equation != null || !run.IsW("r")) result.Add(segment);
                else if (!texts.TryGetValue(run, out var items)) {
                    // The rest of a stored result whose first run already shows the value.
                    if (segment.Text == null || !fieldRuns.Contains(run)) result.Add(segment);
                } else if (!items.Any(item => item.IsField)) result.Add(segment);
                else if (shown.Add(run)) AddFieldRun(run, items);
            }
            while (missing.Count > 0) AddMissingRun();
            return result;

            void AddMissingRun() {
                OfficeXmlNode run = missing.Dequeue().Run;
                AddFieldRun(run, texts[run]);
            }

            // The line breaks and drawings of the run keep their places between its texts.
            void AddFieldRun(OfficeXmlNode run, List<(OfficeXmlNode Run, string Text, bool IsField, OfficeXmlNode SourceChild, PdfCore.PdfPageNumberStyle? FieldStyle)> items) {
                List<WordEquationContentSegment> artifacts = segments.Where(segment => segment.IsRunArtifact && segment.SourceElement == run).ToList();
                var text = new StringBuilder();
                foreach (var item in items) {
                    int index = item.SourceChild.IsNone ? -1 : artifacts.FindIndex(artifact =>
                        artifact.ArtifactElement == item.SourceChild || artifact.ArtifactElement.Ancestors().Any(owner => owner == item.SourceChild));
                    if (index < 0) {
                        text.Append(item.Text);
                        continue;
                    }
                    Flush();
                    result.Add(artifacts[index]);
                    artifacts.RemoveAt(index);
                }
                Flush();
                // A break that is left belongs to the stored result.
                result.AddRange(artifacts.Where(artifact => !artifact.ArtifactElement.IsW("br") && !artifact.ArtifactElement.IsW("cr")));

                void Flush() {
                    if (text.Length > 0) result.Add(WordEquationContentSegment.FromText(text.ToString(), run));
                    text.Clear();
                }
            }
        }

        /// <summary>
        /// The run an equation-paragraph text segment is drawn with, carrying the markup view's
        /// revision formatting when the segment comes from a tracked insertion or deletion.
        /// </summary>
        private static WordParagraph CreateNativeEquationSegmentRun(WordEquationContentSegment segment, WordParagraph paragraph) {
            WordParagraph sourceRun = segment.CreateSourceParagraph(paragraph);
            OfficeXmlNode source = segment.SourceElement;
            if (segment.Equation != null) {
                // An equation inside a tracked change is drawn like the revision's text: a run of its own carries the markup.
                if (segment.EquationElement.IsNone) return sourceRun;
                OfficeXmlNode baseRun = source.IsW("r") ? source : paragraph.Node().CreateElement(WordXml.W, "r");
                OfficeXmlNode equationRun = ApplyNativeTrackedChangeMarkup(baseRun, segment.EquationElement);
                if (equationRun == baseRun) return sourceRun;
                OfficeXmlNode hyperlink = source.IsW("hyperlink") ? source
                    : sourceRun.IsHyperlink ? GetNativeRunHyperlinkNode(source, paragraph.Node()) : default;
                return paragraph._document.RunView(paragraph.Node(), equationRun, hyperlink);
            }
            if (!source.IsW("r")) return sourceRun;
            OfficeXmlNode markupRun = ApplyNativeTrackedChangeMarkup(source);
            if (markupRun == source) return sourceRun;
            return paragraph._document.RunView(paragraph.Node(), markupRun, sourceRun.IsHyperlink ? GetNativeRunHyperlinkNode(source, paragraph.Node()) : default);
        }

        private static OfficeXmlNode GetNativeRunHyperlinkNode(OfficeXmlNode run, OfficeXmlNode paragraph) {
            for (OfficeXmlNode ancestor = run.Parent; ancestor.Exists && ancestor != paragraph; ancestor = ancestor.Parent) {
                if (ancestor.IsW("hyperlink")) return ancestor;
            }
            return default;
        }

        private static string? GetNativeEquationText(WordParagraph paragraph) {
            string[] equationTexts = paragraph._document
                .EquationOccurrences(paragraph.Node())
                .Select(occurrence => occurrence.Equation.Text)
                .Where(text => !string.IsNullOrWhiteSpace(text))
                .ToArray();
            if (equationTexts.Length > 0) {
                return string.Join(" ", equationTexts);
            }

            string ommlText = WordConverterNodes.MathText(paragraph.Node());
            return string.IsNullOrWhiteSpace(ommlText) ? null : ommlText;
        }

        private static NativeHeaderFooterZone MapNativeTextBoxHeaderFooterZone(WordHorizontalPlacement alignment) {
            switch (alignment) {
                case WordHorizontalPlacement.Center:
                    return NativeHeaderFooterZone.Center;
                case WordHorizontalPlacement.Right:
                case WordHorizontalPlacement.Outside:
                    return NativeHeaderFooterZone.Right;
                default:
                    return NativeHeaderFooterZone.Left;
            }
        }

    }
}
