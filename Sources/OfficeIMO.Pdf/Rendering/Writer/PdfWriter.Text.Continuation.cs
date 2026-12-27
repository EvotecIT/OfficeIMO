namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
        private static List<PdfTextRun> BuildTextRunsFromWrappedLines(
            IReadOnlyList<List<RichSeg>> lines,
            int start,
            int count) {
            var runs = new List<PdfTextRun>();
            for (int lineIndex = 0; lineIndex < count; lineIndex++) {
                IReadOnlyList<RichSeg> line = lines[start + lineIndex];
                for (int segmentIndex = 0; segmentIndex < line.Count; segmentIndex++) {
                    RichSeg segment = line[segmentIndex];
                    // A soft interval boundary retains its source separator even though the
                    // next interval starts without a painted leading space.
                    if (segmentIndex > 0 && !segment.LeadingSpace &&
                        line[segmentIndex - 1].EndsWithTextSeparator &&
                        line is RichLine { Fragments: { } fragments } &&
                        fragments.Any(fragment => fragment.Start == segmentIndex))
                        runs.Add(BuildTextRunFromWrappedSegment(" ", (line[segmentIndex - 1].TextSeparatorStyle ?? line[segmentIndex - 1]).WithoutLink(), preserveFootnote: false));
                    if (segment.LeadingIsTab) runs.Add(BuildTextRunFromWrappedSegment("\t", segment.WithoutLink(),
                        preserveFootnote: false, preserveTab: true));
                    if (segment.LeadingSpace && !segment.LeadingIsTab) {
                        AppendPreservedSpaceRuns(runs, segment);
                    }
                    if (segment.InlineElement != null) {
                        PdfTextRun inline = segment.InlineElement is PdfInlineBox { SourceRule: { } sourceRule }
                            ? PdfTextRun.Inline(sourceRule, BuildTextRunFromWrappedSegment(string.Empty, segment))
                            : segment.InlineElement is PdfInlineImage
                                ? PdfTextRun.Inline(segment.InlineElement, BuildTextRunFromWrappedSegment(string.Empty, segment)).WithLayoutAnchor(segment.LayoutAnchor)
                                : PdfTextRun.Inline(segment.InlineElement);
                        runs.Add(segment.FormField == null ? inline : inline.WithFormField(segment.FormField));
                        continue;
                    }

                    string text = segment.Text;
                    if (text.Length == 0 && !segment.IsLineBoxStrut && segment.FootnoteReference == null) {
                        continue;
                    }

                    // A word broken over lines goes back together: in the next frame it may break elsewhere, or not at all.
                    if (segmentIndex == 0 && lineIndex > 0 && lines[start + lineIndex - 1] is { Count: > 0 } previous &&
                        segment.ContinuesHyphenatedWord(previous[previous.Count - 1])) {
                        PdfTextRun joined = runs[runs.Count - 1];
                        runs[runs.Count - 1] = joined.WithText(joined.Text + segment.AuthoredText)
                            .WithLayoutAnchor(PdfTextRun.JoinLayoutAnchorEdges(joined.LayoutAnchor, segment.LayoutAnchor));
                        continue;
                    }

                    runs.Add(BuildTextRunFromWrappedSegment(text, segment));
                }

                if (line.Count > 0 && line[line.Count - 1].EndsWithHardBreak) {
                    runs.Add(BuildTextRunFromWrappedSegment("\n", line[line.Count - 1], preserveFootnote: false));
                } else if (lineIndex + 1 < count) {
                    if (line.Count == 0) {
                        runs.Add(PdfTextRun.LineBreak());
                    } else if (line[line.Count - 1].EndsWithTextSeparator) {
                        runs.Add(BuildTextRunFromWrappedSegment(" ", (line[line.Count - 1].TextSeparatorStyle ?? line[line.Count - 1]).WithoutLink(), preserveFootnote: false));
                    }
                }
            }

            return runs;
        }

        private static PdfTextRun BuildTextRunFromWrappedSegment(string text, RichSeg segment, bool preserveFootnote = true, bool preserveTab = false) {
            // What stands around a segment's own text belongs to its anchor, but is neither the start nor the end of its run.
            string? anchor = segment.LayoutAnchor;
            if (ReferenceEquals(text, segment.Text)) text = segment.AuthoredText;
            else anchor = PdfTextRun.KeepLayoutAnchorEdges(anchor, start: false, end: false);
            var run = new PdfTextRun(
                text,
                segment.Bold,
                segment.Underline,
                segment.Color,
                segment.Italic,
                segment.Strike,
                global::OfficeIMO.OfficeLength.Points(segment.FontSize),
                segment.Font,
                segment.Uri,
                segment.Contents,
                segment.Baseline,
                segment.DestinationName,
                tabLeader: preserveTab ? segment.SourceTabRun?.TabLeader ?? segment.LeadingTabLeader : PdfTabLeaderStyle.None,
                tabAlignment: preserveTab ? segment.SourceTabRun?.TabAlignment ?? segment.LeadingTabAlignment : PdfTabAlignment.Left,
                backgroundColor: segment.BackgroundColor,
                fontFamily: segment.NamedFont?.FamilyName,
                underlineStyle: segment.UnderlineStyle,
                strikethroughStyle: segment.StrikethroughStyle,
                decorationColor: segment.DecorationColor);
            if (preserveTab && segment.SourceTabRun != null) run = run.WithRelativeTabFrom(segment.SourceTabRun);
            if (HasRichTextSpacing(segment.HorizontalTextScaling, segment.CharacterSpacing))
                run = run.WithHorizontalTextScaling(segment.HorizontalTextScaling).WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(segment.CharacterSpacing));
            if (!segment.FeatureSettings.Equals(OfficeIMO.Drawing.OfficeTextFeatureSettings.Default))
                run = run.WithFeatureSettings(segment.FeatureSettings);
            if (segment.TextDirection != OfficeIMO.Drawing.OfficeTextDirection.Auto)
                run = run.WithTextDirection(segment.TextDirection);
            run.ContributesLineBoxDescent = segment.ContributesLineBoxDescent;
            run.IsLineBoxStrut = segment.IsLineBoxStrut;
            // Imported script text already carries its own size, so its offset and stated size travel with it.
            run.BaselineShift = segment.BaselineShift;
            run.ScriptLineBox = segment.ScriptLineBox;
            run.Hyphenation = segment.Hyphenation;
            run.LineBreakRules = segment.LineBreakRules;
            run.Embedding = segment.Embedding;
            run.IsLabel = segment.IsLabel;
            run.Effects = segment.Effects;
            if (!preserveTab && segment.FormField != null) run = run.WithFormField(segment.FormField);
            if (preserveFootnote && segment.FootnoteReference != null && text == segment.Text) run = run.WithFootnoteReference(segment.FootnoteReference);
            return run.WithLayoutAnchor(anchor);
        }

}
