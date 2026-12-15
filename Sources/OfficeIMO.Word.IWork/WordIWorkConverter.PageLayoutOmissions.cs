using OfficeIMO.IWork;

namespace OfficeIMO.Word.IWork;

public static partial class WordIWorkConverter {
    private static IEnumerable<IWorkDiagnostic> PageLayoutOmissions(IWorkPagesProjection projection) {
        var stories = projection.Sections.SelectMany(SelectedRunningStories).Where(HasPositionedRunningText).ToArray();
        if (stories.Any(story => !CanApplyRunningStoryTabs(story, projection.PageLayout))) {
            yield return new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
                "IWORK_PAGES_HEADER_FOOTER_POSITIONS_OMITTED",
                "DOCX retains header and footer text as paragraphs when the source fields cannot share a tab-aligned running line.",
                lossKind: OfficeConversionLossKind.Omission);
        }
        if (stories.Any(story => CanApplyRunningStoryTabs(story, projection.PageLayout))) {
            yield return new IWorkDiagnostic(OfficeDiagnosticSeverity.Information,
                "IWORK_PAGES_HEADER_FOOTER_TEXT_FLOW_APPROXIMATED",
                "DOCX aligns Pages running text with tab stops on a shared line. Text wrapping can differ from independent Pages fields.",
                lossKind: OfficeConversionLossKind.Approximation);
        }
        if (projection.Sections.Any(section => section.InheritsPreviousPageText)
            && projection.Sections.SelectMany(section => section.SelectedHeaderContents.Concat(section.SelectedFooterContents))
                .Any(content => !string.IsNullOrWhiteSpace(content.PlainText))) {
            yield return new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
                "IWORK_PAGES_HEADER_FOOTER_INHERITANCE_OMITTED",
                "DOCX retains recovered header and footer text and omits the explicit Pages previous-section selection.",
                lossKind: OfficeConversionLossKind.Omission);
        }
        if (projection.TextBoxObjects.Any(box => box.Layout is { } layout
                && (layout.ShrinkToFit.HasValue || layout.VerticalAlignment.HasValue
                    || layout.LeftInsetPoints.HasValue || layout.TopInsetPoints.HasValue
                    || layout.RightInsetPoints.HasValue || layout.BottomInsetPoints.HasValue))) {
            yield return new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
                "IWORK_PAGES_TEXT_FRAME_LAYOUT_OMITTED",
                "DOCX retains positioned text and uses Word's text-frame padding, vertical alignment and fitting defaults.",
                lossKind: OfficeConversionLossKind.Omission);
        }
    }
}
