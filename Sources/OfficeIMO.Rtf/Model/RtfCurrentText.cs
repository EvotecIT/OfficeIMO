namespace OfficeIMO.Rtf;

/// <summary>
/// The text a reader of the document sees. <c>ToPlainText</c> returns all text of the model, so it includes text that a tracked
/// change deleted and leaves out the state of a check box. This leaves deleted text out, shows ticked and unticked check
/// boxes, and puts the text box of an inline shape on lines of its own.
/// </summary>
internal static class RtfCurrentText {
    /// <param name="paragraph">The paragraph to read.</param>
    /// <param name="offsets">Receives the offset at which the text of each inline starts.</param>
    internal static string Read(RtfParagraph paragraph, Dictionary<IRtfInline, int>? offsets) {
        var text = new StringBuilder();
        bool afterShape = false;
        foreach (IRtfInline inline in paragraph.Inlines) {
            string part = inline switch {
                RtfRun run => run.RevisionKind == RtfRevisionKind.Deleted ? string.Empty : run.Text,
                RtfField field => Read(field),
                RtfGeneratedText generated => generated.ToPlainText(),
                RtfObject embedded => Read(embedded),
                RtfShape shape => Read(shape),
                RtfBreak lineBreak => RtfParagraph.GetBreakText(lineBreak.Kind),
                _ => string.Empty
            };
            if (part.Length == 0) {
                if (offsets != null) offsets[inline] = text.Length;
                continue;
            }
            bool isShape = inline is RtfShape;
            if ((isShape || afterShape) && text.Length > 0 && text[text.Length - 1] != '\n' && part[0] is not ('\r' or '\n')) text.AppendLine();
            if (offsets != null) offsets[inline] = text.Length;
            text.Append(part);
            afterShape = isShape;
        }
        return text.ToString();
    }

    internal static string Read(RtfParagraph paragraph) => Read(paragraph, null);

    /// <summary>The state of a check box replaces the result its field stores.</summary>
    internal static string Read(RtfField field) =>
        field.FormFieldData?.IsChecked is not bool ticked ? Read(field.Result) : field.IsDeleted ? string.Empty : ticked ? "\u2612" : "\u2610";

    internal static string Read(RtfObject embedded) => Read(embedded.Result);

    internal static string Read(RtfShape shape) => Read(shape.TextBoxParagraphs);

    internal static string Read(RtfHeaderFooter story) => Read(story.Paragraphs);

    internal static string Read(RtfNote note) => Read(note.Paragraphs);

    private static string Read(IEnumerable<RtfParagraph> paragraphs) => string.Join(Environment.NewLine, paragraphs.Select(Read));
}
