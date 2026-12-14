#region QuickStart
using OfficeIMO.Html;
using OfficeIMO.Html.Dom;
using OfficeIMO.Html.Providers;

HtmlDocument source = HtmlConversionDocument.Parse(
    "<h1>Service review</h1><table><tbody><tr id='items'><th>Item</th></tr></tbody></table>").Document;
HtmlElement row = source.QuerySelector("#items")!;
HtmlDocumentFragment cells = AngleSharpHtmlParser.Instance.ParseFragment(
    "<td>Certificates</td><td>Renewed</td>", row, new HtmlParseOptions());

HtmlDocument edited = source.Edit(document => {
    document.QuerySelector("#items")!.AppendChild(document.ImportNode(cells));
});

HtmlConversionDocument report = HtmlConversionDocument.FromDocument(edited);
File.WriteAllText("Service-review.html", report.ExportSourceHtml());
#endregion
