using OfficeIMO.Core;
using OfficeIMO.Html;
using OfficeIMO.Html.Dom;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

internal static partial class PdfEpubConversion {
    /// <summary>
    /// Reads a PDF as a flow of headings, paragraphs, lists, tables and pictures, cleaned up as for a reflowable book:
    /// running headers and footers are left out and words split across lines are joined.
    /// </summary>
    /// <param name="document">The PDF to read.</param>
    /// <param name="saveImage">Keeps a picture's bytes, given with their media type, and returns its name, or null to leave it out.</param>
    /// <param name="token">Cancels the reading.</param>
    internal static IReadOnlyList<PdfReadingBlock> ReadFlow(PdfDocument document, Func<byte[], string, string?> saveImage, CancellationToken token) {
        PdfDocumentReadResult snapshot = document.Read(cancellationToken: token);
        var unresolved = new HashSet<int>(snapshot.Pages.Where(page => !HasBodyText(page)).Select(page => page.PageNumber));
        var blocks = new List<PdfReadingBlock>();
        if (unresolved.Count == snapshot.Pages.Count) {
            blocks.AddRange(snapshot.Pages.Select(page => new PdfReadingBlock(page.PageNumber, PdfReadingBlock.NoText)));
            return blocks;
        }

        const string imagePrefix = "https://officeimo.invalid/pdf-reading/";
        PdfDocumentReadResult textPages = unresolved.Count == 0 ? snapshot :
            snapshot.WithPages(snapshot.Pages.Where(page => !unresolved.Contains(page.PageNumber)).ToArray());
        PdfHtmlConversionResult html = textPages.ToHtmlResult(new PdfHtmlExportOptions {
            DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
            IncludeOutlines = false,
            IncludeRunningContent = false,
            IncludeInlineEmphasis = true,
            IncludeLinkAnnotations = true,
            RegisterImageAsset = (bytes, mediaType) => saveImage(bytes, mediaType) is { } name ? imagePrefix + name : null
        }, token);
        // The source names the page of each picture the conversion had to leave out.
        var missingPictures = new HashSet<string>(html.Report.Warnings.Where(warning => warning.LossKind == OfficeConversionLossKind.Omission)
            .Select(warning => warning.Source), StringComparer.Ordinal);
        HtmlConversionDocument.Parse(html.Value, new HtmlLoadOptions { IncludeNormalizedHtml = false }, token).Edit(content => {
            content.QuerySelector("section.pdf-metadata")?.Remove();
            HtmlElement[] pages = PreparePageSections(content, snapshot, unresolved, new string[snapshot.Pages.Count],
                new Dictionary<int, string>(), token);
            CleanReflowText(content, snapshot, pages, unresolved, token);
            for (int index = 0; index < pages.Length; index++) {
                token.ThrowIfCancellationRequested();
                int page = snapshot.Pages[index].PageNumber;
                if (unresolved.Contains(page)) blocks.Add(new PdfReadingBlock(page, PdfReadingBlock.NoText));
                else foreach (HtmlElement element in pages[index].Children) AddBlocks(blocks, element, page, 0, imagePrefix);
                if (missingPictures.Contains("Page " + page.ToString(System.Globalization.CultureInfo.InvariantCulture) + "/Image"))
                    blocks.Add(new PdfReadingBlock(page, PdfReadingBlock.MissingPicture));
            }
        });
        return blocks;
    }

    private static void AddBlocks(List<PdfReadingBlock> blocks, HtmlElement element, int page, int depth, string imagePrefix) {
        string name = element.LocalName;
        // The links are listed under each page only for programs that read the markup.
        if (element.ClassName.Contains("pdf-link") || element.ClassName.Contains("pdf-form-widget")) return;
        if (name.Length == 2 && name[0] == 'h' && name[1] is >= '1' and <= '6') {
            AddText(blocks, element, page, PdfReadingBlock.Heading, name[1] - '0', null);
        } else if (name is "ul" or "ol") {
            int number = int.TryParse(element.GetAttribute("start"), out int start) ? start : 1;
            foreach (HtmlElement item in element.Children.Where(child => child.LocalName == "li")) {
                AddText(blocks, item, page, PdfReadingBlock.ListItem, depth, name == "ol" ? ListLabel(number, element.GetAttribute("type")) : "•");
                number++;
                foreach (HtmlElement nested in item.Children.Where(child => child.LocalName is "ul" or "ol"))
                    AddBlocks(blocks, nested, page, depth + 1, imagePrefix);
            }
        } else if (name == "table") {
            var rows = element.QuerySelectorAll("tr").Select(row => (IReadOnlyList<string>)row.Children
                .Where(cell => cell.LocalName is "td" or "th").Select(cell => Collapse(cell.TextContent).Trim()).ToArray())
                .Where(row => row.Count > 0).ToArray();
            if (rows.Length > 0) blocks.Add(new PdfReadingBlock(page, PdfReadingBlock.Table, Rows: rows));
        } else if (name == "img") {
            if (element.GetAttribute("src") is { } source && source.StartsWith(imagePrefix, StringComparison.Ordinal))
                blocks.Add(new PdfReadingBlock(page, PdfReadingBlock.Picture, Image: source.Substring(imagePrefix.Length),
                    Text: element.GetAttribute("alt") is { Length: > 0 } alt ? [new PdfReadingRun(alt)] : null));
        } else if (name == "dl") {
            // A contents line or price list: the entry, then what its dots lead to.
            string text = string.Join("  ", element.Children.Select(child => Collapse(child.TextContent).Trim()).Where(part => part.Length > 0));
            if (text.Length > 0) blocks.Add(new PdfReadingBlock(page, PdfReadingBlock.Paragraph, Text: [new PdfReadingRun(text)]));
        } else if (element.QuerySelector("img, table, ul, ol, p, h1, h2, h3, h4, h5, h6, dl") != null) {
            foreach (HtmlElement child in element.Children) {
                if (child.LocalName != "figcaption") AddBlocks(blocks, child, page, depth, imagePrefix);
            }
        } else if (!element.ClassName.Contains("pdf-image-placeholder")) {
            AddText(blocks, element, page, element.ClassName.Contains("pdf-footnote") ? PdfReadingBlock.Footnote : PdfReadingBlock.Paragraph, 0, null);
        }
    }

    private static string ListLabel(int number, string? type) => (number < 1
        ? number.ToString(System.Globalization.CultureInfo.InvariantCulture)
        : OfficeNumberFormatter.Format(number, type switch {
            "a" => OfficeNumberStyle.LowerLetter,
            "A" => OfficeNumberStyle.UpperLetter,
            "i" => OfficeNumberStyle.LowerRoman,
            "I" => OfficeNumberStyle.UpperRoman,
            _ => OfficeNumberStyle.Decimal
        })) + ".";

    private static void AddText(List<PdfReadingBlock> blocks, HtmlElement element, int page, string kind, int level, string? marker) {
        var runs = new List<PdfReadingRun>();
        AddRuns(runs, element, bold: false, italic: false, link: null);
        if (runs.Any(run => !string.IsNullOrWhiteSpace(run.Text)))
            blocks.Add(new PdfReadingBlock(page, kind, level, runs, Marker: marker));
    }

    private static void AddRuns(List<PdfReadingRun> runs, HtmlElement element, bool bold, bool italic, string? link) {
        foreach (HtmlNode node in element.ChildNodes) {
            if (node.Kind == HtmlNodeKind.Text) {
                string text = Collapse(node.TextContent);
                if (runs.Count == 0 || runs[runs.Count - 1].Text.EndsWith(" ", StringComparison.Ordinal)) text = text.TrimStart(' ');
                if (text.Length > 0) runs.Add(new PdfReadingRun(text, bold, italic, link));
            } else if (node is HtmlElement child && child.LocalName is not ("ul" or "ol")
                && child.GetAttribute("role") != "doc-backlink") { // The clean-up adds the way back from a footnote for books.
                string? target = child.LocalName == "a" && child.GetAttribute("href") is { } href && IsWebLink(href) ? href : link;
                AddRuns(runs, child, bold || child.LocalName is "strong" or "b", italic || child.LocalName is "em" or "i", target);
            }
        }
    }

    private static bool IsWebLink(string href) => Uri.TryCreate(href, UriKind.Absolute, out Uri? uri) &&
        uri.Scheme is "https" or "http" or "mailto";

    private static string Collapse(string text) => System.Text.RegularExpressions.Regex.Replace(text, @"[ \t\r\n\f]+", " ");
}

/// <summary>One part of a PDF read as flowing text, and the page it is on.</summary>
/// <param name="Page">The page number, from 1.</param>
/// <param name="Kind">heading, paragraph, item, table, image, footnote, noText for a page without readable text, or missingImage for a page with a picture that was left out.</param>
/// <param name="Level">A heading's level from 1, or how deep a list item is nested from 0.</param>
/// <param name="Text">The text, or a picture's description.</param>
/// <param name="Marker">A list item's bullet or number.</param>
/// <param name="Rows">A table's cells.</param>
/// <param name="Image">The name a picture was saved under.</param>
internal sealed record PdfReadingBlock(int Page, string Kind, int Level = 0, IReadOnlyList<PdfReadingRun>? Text = null,
    string? Marker = null, IReadOnlyList<IReadOnlyList<string>>? Rows = null, string? Image = null) {
    internal const string Heading = "heading", Paragraph = "paragraph", ListItem = "item", Table = "table", Picture = "image",
        Footnote = "footnote", NoText = "noText", MissingPicture = "missingImage";
}

/// <summary>Text in one style.</summary>
internal sealed record PdfReadingRun(string Text, bool Bold = false, bool Italic = false, string? Link = null);
