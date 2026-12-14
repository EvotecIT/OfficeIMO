# Hyperlink lists with formatting reuse

This example demonstrates how to build two bullet lists of hyperlinks where the second list reuses the formatting from the first one.

```csharp
using (WordDocument document = WordDocument.Create(filePath)) {
    var first = document.AddList(WordListStyle.Bulleted);
    WordHyperlink google = first.AddItem("").AddHyperlink("Google", new Uri("https://google.com"), addStyle: true);
    google.Paragraph.Bold = true;
    WordHyperlink bing = first.AddItem("").AddHyperlink("Bing", new Uri("https://bing.com"), addStyle: true);
    bing.Paragraph.Italic = true;
    WordHyperlink yahoo = first.AddItem("").AddHyperlink("Yahoo", new Uri("https://yahoo.com"), addStyle: true);
    yahoo.Paragraph.Color = Color.Purple;

    document.AddParagraph("Some paragraph separating the lists.");
    document.AddParagraph("Another paragraph.");

    var second = document.AddList(WordListStyle.Bulleted);
    second.AddItem("").AddHyperlink("DuckDuckGo", new Uri("https://duckduckgo.com")).CopyFormattingFrom(google);
    second.AddItem("").AddHyperlink("Startpage", new Uri("https://startpage.com")).CopyFormattingFrom(bing);
    second.AddItem("").AddHyperlink("GitHub", new Uri("https://github.com")).CopyFormattingFrom(yahoo);

    document.Save();
}
```
