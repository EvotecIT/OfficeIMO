using OfficeIMO.Drawing;
using OfficeIMO.IWork;

namespace OfficeIMO.Word.IWork;

public static partial class WordIWorkConverter {
    private static void AddSectionHeadersAndFooters(WordSection target, IWorkPagesSection source,
        IWorkPageLayout? pageLayout, IWorkNativeListCatalog nativeLists, bool hasAnyEvenPageTemplate,
        CancellationToken cancellationToken) {
        if (source.HasDefaultPageTemplate) {
            AddRunningStory(source.DefaultPageHeaders, target.PageSetup.Header.AddParagraph, pageLayout, nativeLists, cancellationToken);
            AddRunningStory(source.DefaultPageFooters, target.PageSetup.Footer.AddParagraph, pageLayout, nativeLists, cancellationToken);
        }
        if (source.DifferentFirstPage || source.HideFirstPageHeadersAndFooters) {
            WordHeader header = target.PageSetup.FirstPageHeader;
            WordFooter footer = target.PageSetup.FirstPageFooter;
            if (!source.HideFirstPageHeadersAndFooters) {
                AddRunningStory(source.FirstPageHeaders, header.AddParagraph, pageLayout, nativeLists, cancellationToken);
                AddRunningStory(source.FirstPageFooters, footer.AddParagraph, pageLayout, nativeLists, cancellationToken);
            }
        }
        if (hasAnyEvenPageTemplate) {
            AddRunningStory(source.DifferentOddAndEvenPages ? source.EvenPageHeaders : source.DefaultPageHeaders,
                target.PageSetup.EvenPageHeader.AddParagraph, pageLayout, nativeLists, cancellationToken);
            AddRunningStory(source.DifferentOddAndEvenPages ? source.EvenPageFooters : source.DefaultPageFooters,
                target.PageSetup.EvenPageFooter.AddParagraph, pageLayout, nativeLists, cancellationToken);
        }
    }

    private static IEnumerable<IReadOnlyList<IWorkPagesRunningText>> SelectedRunningStories(IWorkPagesSection section) {
        yield return section.DefaultPageHeaders;
        yield return section.DefaultPageFooters;
        if (section.DifferentFirstPage && !section.HideFirstPageHeadersAndFooters) {
            yield return section.FirstPageHeaders;
            yield return section.FirstPageFooters;
        }
        if (section.DifferentOddAndEvenPages) {
            yield return section.EvenPageHeaders;
            yield return section.EvenPageFooters;
        }
    }

    private static void AddRunningStory(IReadOnlyList<IWorkPagesRunningText> stories,
        Func<string, WordParagraph> addParagraph, IWorkPageLayout? layout, IWorkNativeListCatalog nativeLists,
        CancellationToken cancellationToken) {
        if (!HasPositionedRunningText(stories) || !CanApplyRunningStoryTabs(stories, layout)) {
            foreach (IWorkPagesRunningText story in stories)
                AddRichText(story.Content, addParagraph, nativeLists, cancellationToken: cancellationToken);
            return;
        }

        long width = RunningStoryWidthTwips(layout!);
        WordParagraph paragraph = addParagraph(string.Empty);
        InitializeParagraphSpacing(paragraph);
        paragraph.ParagraphAlignment = WordParagraphAlignment.Left;
        // The shared line has one paragraph mark. Use the leading field's effective size.
        IWorkTextParagraph leading = stories[0].Content.Paragraphs[0];
        if ((leading.Runs.FirstOrDefault()?.Style.FontSizePoints ?? leading.Style.TextStyle.FontSizePoints) is double size) {
            paragraph.FontSize = OfficeLength.Points(size);
            paragraph.CopyRunFormattingToParagraphMark();
        }
        paragraph.AddTabStop(OfficeLength.Points(((width + 1) / 2) / 20d), WordTabAlignment.Center);
        paragraph.AddTabStop(OfficeLength.Points(width / 20d), WordTabAlignment.Right);

        int position = 1;
        foreach (IWorkPagesRunningText story in stories) {
            while (position < story.Position) {
                paragraph.AddTab();
                position++;
            }
            IWorkTextParagraph sourceParagraph = story.Content.Paragraphs[0];
            foreach (IWorkTextRun run in sourceParagraph.Runs) {
                cancellationToken.ThrowIfCancellationRequested();
                AddStyledTextRun(paragraph, run, defaultStyle: sourceParagraph.Style.TextStyle);
            }
        }
    }

    private static bool HasRunningText(IWorkPagesRunningText story) => !string.IsNullOrWhiteSpace(story.Content.PlainText);

    private static bool HasPositionedRunningText(IReadOnlyList<IWorkPagesRunningText> stories) =>
        stories.Any(story => story.Position > 1 && HasRunningText(story));

    private static bool CanApplyRunningStoryTabs(IReadOnlyList<IWorkPagesRunningText> stories, IWorkPageLayout? layout) =>
        layout != null && CanApplyPageLayout(layout) && RunningStoryWidthTwips(layout) is > 1 and <= int.MaxValue
        && stories.All(story => story.Position is >= 1 and <= 3 && HasRunningText(story)
            && story.Content.IsComplete && story.Content.Paragraphs.Count == 1
            && CanShareRunningLine(story.Content.Paragraphs[0]));

    private static long RunningStoryWidthTwips(IWorkPageLayout layout) =>
        (long)ToTwips(layout.WidthPoints) - ToTwips(layout.LeftMarginPoints) - ToTwips(layout.RightMarginPoints);

    private static bool CanShareRunningLine(IWorkTextParagraph paragraph) {
        string text = paragraph.Text;
        IWorkParagraphStyle style = paragraph.Style;
        // Stops on the individual fields are inactive when their text has no tab characters.
        return paragraph.ListLevel < 0 && paragraph.BreakKind is IWorkParagraphBreakKind.None or IWorkParagraphBreakKind.Paragraph
            && paragraph.Runs.All(run => run.InlineObject == null)
            && !text.Any(char.IsControl) && text.IndexOf('\u2028') < 0 && text.IndexOf('\u2029') < 0
            && OfficeTextElements.ResolveBaseDirection(text) != OfficeTextDirection.RightToLeft
            && style.Alignment is null or IWorkTextAlignment.Natural or IWorkTextAlignment.Left
            && style.FirstLineIndentPoints.GetValueOrDefault() == 0 && style.LeftIndentPoints.GetValueOrDefault() == 0
            && style.RightIndentPoints.GetValueOrDefault() == 0 && style.SpaceBeforePoints.GetValueOrDefault() == 0
            && style.SpaceAfterPoints.GetValueOrDefault() == 0 && style.LineSpacingMultiplier.GetValueOrDefault(1) == 1
            && style.PageBreakBefore != true && style.KeepWithNext != true && style.KeepLinesTogether != true;
    }
}
