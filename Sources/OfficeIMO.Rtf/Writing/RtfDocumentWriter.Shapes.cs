namespace OfficeIMO.Rtf.Writing;

internal static partial class RtfDocumentWriter {
    private static void WriteShape(StringBuilder builder, RtfShape shape, RtfWriteContext context) {
        builder.Append(@"{\shp{\*\shpinst");
        foreach (RtfShapeInstruction instruction in shape.Instructions) {
            builder.Append('\\');
            builder.Append(instruction.Name);
            if (instruction.HasParameter && instruction.Parameter.HasValue) {
                builder.Append(instruction.Parameter.Value.ToString(CultureInfo.InvariantCulture));
            }
        }

        foreach (RtfShapeProperty property in shape.Properties) {
            builder.Append(@"{\sp{\sn ");
            builder.Append(EscapeText(property.Name, context.UnicodeSkipCount));
            builder.Append(@"}{\sv ");
            builder.Append(EscapeText(property.Value, context.UnicodeSkipCount));
            builder.Append("}}");
        }

        if (shape.TextBoxParagraphs.Count > 0) {
            string text = WriteTextBox(shape.TextBoxParagraphs);
            // Text that only repeats the words of WordArt would become a text box on top of it.
            if (shape.ArtText is not { } artText || text != WriteTextBox(RtfShape.SplitArtText(artText).Select(static line => {
                var paragraph = new RtfParagraph();
                if (line.Length > 0) paragraph.AddText(line);
                return paragraph;
            }))) builder.Append(@"{\shptxt").Append(text).Append('}');
        }

        string WriteTextBox(IEnumerable<RtfParagraph> paragraphs) {
            var text = new StringBuilder();
            foreach (RtfParagraph paragraph in paragraphs) WriteParagraph(text, paragraph, context);
            return text.ToString();
        }

        builder.Append("}}");
    }
}
