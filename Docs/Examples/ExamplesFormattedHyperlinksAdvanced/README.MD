# Advanced formatted hyperlinks

This example demonstrates how to duplicate hyperlinks, insert new links around an existing one and reuse the formatting.
It also shows that the helper methods work in headers and footers.

```csharp
using (WordDocument document = WordDocument.Create(filePath)) {
    var paragraph = document.AddParagraph("Visit ");
    WordHyperlink baseLink = paragraph.AddHyperlink("Google", new Uri("https://google.com"), addStyle: true);
    baseLink.Paragraph.Bold = true;

    baseLink.InsertFormattedHyperlinkBefore("Bing", new Uri("https://bing.com"));
    var duplicate = WordHyperlink.DuplicateHyperlink(baseLink);
    duplicate.Text = "Google Copy";

    var yahoo = baseLink.InsertFormattedHyperlinkAfter("Yahoo", new Uri("https://yahoo.com"));
    yahoo.CopyFormattingFrom(baseLink);

    var headerPara = document.PageSetup.Header.AddParagraph("Search with ");
    var duck = headerPara.AddHyperlink("DuckDuckGo", new Uri("https://duckduckgo.com"), addStyle: true);
    duck.InsertFormattedHyperlinkAfter("Startpage", new Uri("https://startpage.com"));

    var footerPara = document.PageSetup.Footer.AddParagraph("Code on ");
    var gitHub = footerPara.AddHyperlink("GitHub", new Uri("https://github.com"), addStyle: true);
    gitHub.InsertFormattedHyperlinkBefore("GitLab", new Uri("https://gitlab.com"));

    document.Save();
}
```
