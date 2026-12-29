#pragma warning disable RS0026 // Text and callback paragraph forms share AddParagraph and its optional layout parameters.
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    /// <summary>Appends a paragraph to the current flow and returns it.</summary>
    /// <param name="text">Optional first text run, formatted from the paragraph run defaults.</param>
    /// <param name="alignment">Paragraph alignment. The default, Start, is the right edge for a paragraph whose first strong character is right-to-left.</param>
    /// <param name="color">Optional text colour; it becomes <see cref="PdfTextRunDefaults.Color"/> and the colour of runs that carry none.</param>
    /// <param name="style">Optional paragraph layout style.</param>
    /// <returns>The paragraph. It stays editable until the document is laid out, so <c>AddParagraph().AddText("x").Bold()</c> renders bold text.</returns>
    public PdfParagraph AddParagraph(string? text = null, OfficeAlignment alignment = OfficeAlignment.Start, global::OfficeIMO.OfficeColor? color = null, PdfParagraphStyle? style = null) {
        var paragraph = new PdfParagraph(alignment, color, this);
        if (text != null) paragraph.AddText(text);
        AddBlock(paragraph.CreateBlock(style));
        return paragraph;
    }

    /// <summary>Appends a paragraph built by a callback and returns it.</summary>
    /// <param name="build">Adds and formats the paragraph runs.</param>
    /// <param name="alignment">Paragraph alignment. The default, Start, is the right edge for a paragraph whose first strong character is right-to-left.</param>
    /// <param name="color">Optional text colour; it becomes <see cref="PdfTextRunDefaults.Color"/> and the colour of runs that carry none.</param>
    /// <param name="style">Optional paragraph layout style.</param>
    public PdfParagraph AddParagraph(System.Action<PdfParagraph> build, OfficeAlignment alignment = OfficeAlignment.Start, global::OfficeIMO.OfficeColor? color = null, PdfParagraphStyle? style = null) {
        Guard.NotNull(build, nameof(build));
        var paragraph = new PdfParagraph(alignment, color, this);
        build(paragraph);
        AddBlock(paragraph.CreateBlock(style));
        return paragraph;
    }

    // Chaining form used by adapters and tests that compose a document in one expression.
    internal PdfDocument Paragraph(System.Action<PdfParagraph> build, OfficeAlignment alignment = OfficeAlignment.Start, global::OfficeIMO.OfficeColor? color = null, PdfParagraphStyle? style = null) {
        AddParagraph(build, alignment, color, style);
        return this;
    }

    /// <summary>
    /// Higher-level composition model (page size/margins/footer + content), similar to other document DSLs.
    /// Sugar only; composes into the same PdfDocument blocks and options.
    /// </summary>
    public PdfDocument Compose(System.Action<PdfDocumentScope> compose) {
        Guard.NotNull(compose, nameof(compose));
        var c = new PdfDocumentScope(this);
        compose(c);
        return this;
    }

    /// <summary>Adds a horizontal rule (line) spanning the content width.</summary>
    internal PdfDocument HR(double? thickness = null, global::OfficeIMO.OfficeColor? color = null, double? spacingBefore = null, double? spacingAfter = null, PdfHorizontalRuleStyle? style = null) {
        AddBlock(new HorizontalRuleBlock(CreateHorizontalRuleStyle(thickness, color, spacingBefore, spacingAfter, style)));
        return this;
    }

    /// <summary>Adds a named bookmark at the current flow position.</summary>
    internal PdfDocument Bookmark(string name) {
        AddBlock(new BookmarkBlock(name));
        return this;
    }

    /// <summary>Records <paramref name="anchor"/>, such as a page mark, at the current flow position. See <see cref="PdfTextRun.LayoutAnchor"/>.</summary>
    internal PdfDocument LayoutAnchor(string anchor) {
        AddBlock(new BookmarkBlock(anchor) { IsLayoutAnchor = true });
        return this;
    }
}
